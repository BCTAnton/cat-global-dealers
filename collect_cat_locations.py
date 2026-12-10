import json
import math
import time
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import requests
from openpyxl.styles import Alignment, Font, PatternFill
from playwright.sync_api import sync_playwright
from openpyxl.utils import get_column_letter


# ============================================================
# SETTINGS
# ============================================================

API_URL = "https://www.cat.com/dealer-locator/api/dealers"

OUTPUT_FILE = Path("Cat_North_America_Locations.xlsx")
CHECKPOINT_FILE = Path("cat_north_america_checkpoint.json")

NORTH_AMERICA_BOUNDS = {
    "min_lat": 7.0,
    "max_lat": 83.0,
    "min_lon": -170.0,
    "max_lon": -50.0,
}

RESULT_LIMIT = 100

# Starting geographic cell size.
# Six degrees produces a corner radius below approximately 500 km
# near the equator.
INITIAL_CELL_SIZE = 6.0

# Dense areas are repeatedly divided until reaching this size.
MIN_CELL_SIZE = 0.1875

# Pause between requests. Increase this if the website returns 429.
REQUEST_DELAY_SECONDS = 0.40

MAX_RETRIES = 4
REQUEST_TIMEOUT_SECONDS = 45

HEADERS = {
    "Accept": "application/json",
    "Referer": "https://www.cat.com/en_US/support/dealer-locator",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120 Safari/537.36"
    ),
}

session = requests.Session()
session.headers.update(HEADERS)
session.verify = True

browser_playwright = None
browser = None
browser_context = None
browser_page = None


# ============================================================
# GEOGRAPHIC FUNCTIONS
# ============================================================

def haversine_km(lat1, lon1, lat2, lon2):
    """
    Return the great-circle distance between two points in kilometers.
    """

    earth_radius_km = 6371.0088

    lat1_rad = math.radians(lat1)
    lat2_rad = math.radians(lat2)

    delta_lat = math.radians(lat2 - lat1)
    delta_lon = math.radians(lon2 - lon1)

    a = (
        math.sin(delta_lat / 2) ** 2
        + math.cos(lat1_rad)
        * math.cos(lat2_rad)
        * math.sin(delta_lon / 2) ** 2
    )

    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))

    return earth_radius_km * c


def cell_center(cell):
    return (
        (cell["min_lat"] + cell["max_lat"]) / 2,
        (cell["min_lon"] + cell["max_lon"]) / 2,
    )


def cell_radius_km(cell):
    """
    Calculate the distance from the cell center to the farthest corner.
    Add a small buffer so neighboring search circles overlap.
    """

    center_lat, center_lon = cell_center(cell)

    corners = [
        (cell["min_lat"], cell["min_lon"]),
        (cell["min_lat"], cell["max_lon"]),
        (cell["max_lat"], cell["min_lon"]),
        (cell["max_lat"], cell["max_lon"]),
    ]

    distances = [
        haversine_km(center_lat, center_lon, lat, lon)
        for lat, lon in corners
    ]

    return max(distances) * 1.08


def cell_size(cell):
    return max(
        cell["max_lat"] - cell["min_lat"],
        cell["max_lon"] - cell["min_lon"],
    )


def split_cell(cell):
    """
    Divide a geographic cell into four smaller cells.
    """

    middle_lat = (cell["min_lat"] + cell["max_lat"]) / 2
    middle_lon = (cell["min_lon"] + cell["max_lon"]) / 2

    next_depth = cell["depth"] + 1

    return [
        {
            "min_lat": cell["min_lat"],
            "max_lat": middle_lat,
            "min_lon": cell["min_lon"],
            "max_lon": middle_lon,
            "depth": next_depth,
        },
        {
            "min_lat": cell["min_lat"],
            "max_lat": middle_lat,
            "min_lon": middle_lon,
            "max_lon": cell["max_lon"],
            "depth": next_depth,
        },
        {
            "min_lat": middle_lat,
            "max_lat": cell["max_lat"],
            "min_lon": cell["min_lon"],
            "max_lon": middle_lon,
            "depth": next_depth,
        },
        {
            "min_lat": middle_lat,
            "max_lat": cell["max_lat"],
            "min_lon": middle_lon,
            "max_lon": cell["max_lon"],
            "depth": next_depth,
        },
    ]


def create_north_america_cells():
    """Create the initial North America-only search grid."""

    cells = []
    latitude = NORTH_AMERICA_BOUNDS["min_lat"]

    while latitude < NORTH_AMERICA_BOUNDS["max_lat"]:
        longitude = NORTH_AMERICA_BOUNDS["min_lon"]

        while longitude < NORTH_AMERICA_BOUNDS["max_lon"]:
            cells.append(
                {
                    "min_lat": latitude,
                    "max_lat": min(
                        latitude + INITIAL_CELL_SIZE,
                        NORTH_AMERICA_BOUNDS["max_lat"],
                    ),
                    "min_lon": longitude,
                    "max_lon": min(
                        longitude + INITIAL_CELL_SIZE,
                        NORTH_AMERICA_BOUNDS["max_lon"],
                    ),
                    "depth": 0,
                }
            )

            longitude += INITIAL_CELL_SIZE

        latitude += INITIAL_CELL_SIZE

    return cells


def is_in_north_america(dealer):
    try:
        latitude = float(dealer.get("lat"))
        longitude = float(dealer.get("lon"))
    except (TypeError, ValueError):
        return False

    return (
        NORTH_AMERICA_BOUNDS["min_lat"] <= latitude <= NORTH_AMERICA_BOUNDS["max_lat"]
        and NORTH_AMERICA_BOUNDS["min_lon"] <= longitude <= NORTH_AMERICA_BOUNDS["max_lon"]
    )


# ============================================================
# API FUNCTIONS
# ============================================================

def start_browser_session():
    global browser_playwright, browser, browser_context, browser_page

    browser_playwright = sync_playwright().start()
    browser = browser_playwright.chromium.launch(headless=True)
    browser_context = browser.new_context(
        locale="en-US",
        user_agent=HEADERS["User-Agent"],
    )
    browser_page = browser_context.new_page()
    response = browser_page.goto(
        "https://www.cat.com/en_US/support/dealer-locator",
        wait_until="domcontentloaded",
        timeout=60_000,
    )

    if response is None or response.status >= 400:
        raise RuntimeError("Could not open the Cat dealer locator page.")


def stop_browser_session():
    global browser_playwright, browser, browser_context, browser_page

    if browser_context is not None:
        browser_context.close()
    if browser is not None:
        browser.close()
    if browser_playwright is not None:
        browser_playwright.stop()

    browser_playwright = None
    browser = None
    browser_context = None
    browser_page = None


def request_dealers(latitude, longitude, distance):
    params = {
        "lat": round(latitude, 6),
        "lon": round(longitude, 6),
        "distance": round(distance, 4),
        "size": RESULT_LIMIT,
    }

    if browser_page is not None:
        for attempt in range(1, MAX_RETRIES + 1):
            try:
                result = browser_page.evaluate(
                    """
                    async ({lat, lon, distance, size}) => {
                        const url = new URL('/dealer-locator/api/dealers', location.origin);
                        url.searchParams.set('lat', lat);
                        url.searchParams.set('lon', lon);
                        url.searchParams.set('distance', distance);
                        url.searchParams.set('size', size);
                        const response = await fetch(url, {
                            headers: {Accept: 'application/json'},
                            credentials: 'same-origin'
                        });
                        const text = await response.text();
                        return {status: response.status, url: response.url, text: text};
                    }
                    """,
                    {
                        "lat": str(params["lat"]),
                        "lon": str(params["lon"]),
                        "distance": str(params["distance"]),
                        "size": str(params["size"]),
                    },
                )

                if result["status"] == 429:
                    wait_seconds = min(60, 5 * attempt)
                    print(f"Rate limited. Waiting {wait_seconds} seconds.")
                    time.sleep(wait_seconds)
                    continue

                if result["status"] >= 400:
                    raise RuntimeError(
                        f"Cat API returned HTTP {result['status']}"
                    )

                data = json.loads(result["text"])
                if not isinstance(data, dict):
                    raise ValueError("API returned a non-object response.")

                return data, result["url"]

            except (RuntimeError, json.JSONDecodeError, ValueError) as error:
                if attempt == MAX_RETRIES:
                    raise error

                wait_seconds = 3 * attempt
                print(
                    f"Request failed on attempt {attempt}: {error}. "
                    f"Waiting {wait_seconds} seconds."
                )
                time.sleep(wait_seconds)

        raise RuntimeError("Browser request failed unexpectedly.")

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = session.get(
                API_URL,
                params=params,
                timeout=REQUEST_TIMEOUT_SECONDS,
            )

            if response.status_code == 429:
                wait_seconds = min(60, 5 * attempt)

                print(
                    f"Rate limited. Waiting {wait_seconds} seconds."
                )

                time.sleep(wait_seconds)
                continue

            response.raise_for_status()

            data = response.json()

            if not isinstance(data, dict):
                raise ValueError("API returned a non-object response.")

            return data, response.url

        except (
            requests.RequestException,
            json.JSONDecodeError,
            ValueError,
        ) as error:

            if attempt == MAX_RETRIES:
                raise error

            wait_seconds = 3 * attempt

            print(
                f"Request failed on attempt {attempt}: {error}. "
                f"Waiting {wait_seconds} seconds."
            )

            time.sleep(wait_seconds)

    raise RuntimeError("Request failed unexpectedly.")


# ============================================================
# CHECKPOINT FUNCTIONS
# ============================================================

def save_checkpoint(dealers_by_id, pending_cells, search_log):
    checkpoint = {
        "saved_at_utc": datetime.now(timezone.utc).isoformat(),
        "dealers_by_id": dealers_by_id,
        "pending_cells": pending_cells,
        "search_log": search_log,
    }

    with CHECKPOINT_FILE.open(
        "w",
        encoding="utf-8",
    ) as file:
        json.dump(checkpoint, file, ensure_ascii=False)


def load_checkpoint():
    if not CHECKPOINT_FILE.exists():
        return {}, create_north_america_cells(), []

    print("Existing checkpoint found.")

    with CHECKPOINT_FILE.open(
        "r",
        encoding="utf-8",
    ) as file:
        checkpoint = json.load(file)

    dealers_by_id = checkpoint.get("dealers_by_id", {})
    pending_cells = checkpoint.get("pending_cells", [])
    search_log = checkpoint.get("search_log", [])

    print(
        f"Resuming with {len(dealers_by_id):,} unique locations "
        f"and {len(pending_cells):,} pending cells."
    )

    return dealers_by_id, pending_cells, search_log


# ============================================================
# DATA CLEANING FUNCTIONS
# ============================================================

def unique_text(values):
    cleaned_values = {
        str(value).strip()
        for value in values
        if value is not None and str(value).strip()
    }

    return "; ".join(sorted(cleaned_values))


def get_service_types(services):
    return {
        service.get("service_type")
        for service in services or []
        if service.get("service_type")
    }


def get_service_descriptions(services):
    return unique_text(
        service.get("service_desc")
        for service in services or []
    )


def get_service_phone(services, service_type):
    for service in services or []:
        if service.get("service_type") == service_type:
            return service.get("service_phone")

    return None


def extract_country_from_address(address):
    """
    Cat normally places the country at the end of the address.
    This is a practical extraction, not an authoritative geocode.
    """

    if not address:
        return None

    parts = [
        part.strip()
        for part in str(address).split(",")
        if part.strip()
    ]

    return parts[-1] if parts else None


def classify_location(dealer):
    services = dealer.get("services") or []
    divisions = dealer.get("product_divisions") or []
    service_types = get_service_types(services)

    if dealer.get("sub_dealer") is True:
        return "Authorized Parts & Service"

    if "Machines" in divisions:
        return "Equipment Branch"

    if (
        "Cat Rentals" in divisions
        or "crs" in service_types
        or "heavyrents" in service_types
    ):
        return "Rental Location"

    if "Electric Power Generation" in divisions:
        return "Power Systems"

    if any("Engine" in division for division in divisions):
        return "Engine Location"

    return "Other Cat Location"


def dealers_to_dataframe(dealers_by_id):
    rows = []

    collected_date = datetime.now(timezone.utc).date().isoformat()

    for dealer in dealers_by_id.values():
        if not is_in_north_america(dealer):
            continue

        services = dealer.get("services") or []
        product_divisions = dealer.get("product_divisions") or []
        service_types = get_service_types(services)

        address = dealer.get("address")

        rows.append(
            {
                "Location ID": dealer.get("id"),
                "Manufacturers": "Cat",
                "Name": dealer.get("name"),
                "Dealer Organization": dealer.get("dealer_name"),
                "Branch": dealer.get("location_name"),
                "Address": address,
                "City": dealer.get("city"),
                "Country": extract_country_from_address(address),
                "County": None,
                "State / Region": None,
                "ZIP / Postal Code": None,
                "Latitude": dealer.get("lat"),
                "Longitude": dealer.get("lon"),
                "Products": unique_text(product_divisions),
                "Services": get_service_descriptions(services),
                "Location Category": classify_location(dealer),
                "Location Type": dealer.get("badge"),
                "Sub Dealer": dealer.get("sub_dealer"),
                "New Sales": "new" in service_types,
                "Used Sales": "used" in service_types,
                "Parts": "parts" in service_types,
                "Service": "service" in service_types,
                "Heavy Rentals": "heavyrents" in service_types,
                "Cat Rentals": "crs" in service_types,
                "Generator Rentals": "generation" in service_types,
                "Machines": "Machines" in product_divisions,
                "Attachments": "Attachments" in product_divisions,
                "Industrial Engines": (
                    "Industrial Engines" in product_divisions
                ),
                "Marine Engines": (
                    "Marine Engines" in product_divisions
                ),
                "Truck Engines": (
                    "Truck Engines" in product_divisions
                ),
                "Electric Power Generation": (
                    "Electric Power Generation"
                    in product_divisions
                ),
                "Phone": dealer.get("phone"),
                "New Sales Phone": get_service_phone(
                    services,
                    "new",
                ),
                "Parts Phone": get_service_phone(
                    services,
                    "parts",
                ),
                "Service Phone": get_service_phone(
                    services,
                    "service",
                ),
                "Email": dealer.get("email"),
                "Website": dealer.get("website"),
                "Time Zone": dealer.get("time_zone"),
                "Collected Date": collected_date,
                "Source": (
                    "https://www.cat.com/"
                    "en_US/support/dealer-locator"
                ),
            }
        )

    dataframe = pd.DataFrame(rows)

    if not dataframe.empty:
        dataframe = dataframe.sort_values(
            by=[
                "Country",
                "Dealer Organization",
                "City",
                "Name",
            ],
            na_position="last",
        )

    return dataframe


# ============================================================
# EXCEL FUNCTIONS
# ============================================================

def format_excel_sheet(worksheet):
    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78",
    )

    header_font = Font(
        color="FFFFFF",
        bold=True,
    )

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for column_cells in worksheet.columns:
        column_letter = get_column_letter(column_cells[0].column)

        maximum_length = 0

        for cell in column_cells[:500]:
            if cell.value is not None:
                maximum_length = max(
                    maximum_length,
                    len(str(cell.value)),
                )

        worksheet.column_dimensions[column_letter].width = min(
            maximum_length + 2,
            45,
        )


def export_excel(dealers_by_id, search_log):
    dealers_df = dealers_to_dataframe(dealers_by_id)
    search_df = pd.DataFrame(search_log)

    if dealers_df.empty:
        country_summary_df = pd.DataFrame(
            columns=["Country", "Location Count"]
        )

        category_summary_df = pd.DataFrame(
            columns=["Location Category", "Location Count"]
        )
    else:
        country_summary_df = (
            dealers_df.groupby(
                "Country",
                dropna=False,
            )
            .size()
            .reset_index(name="Location Count")
            .sort_values(
                "Location Count",
                ascending=False,
            )
        )

        category_summary_df = (
            dealers_df.groupby(
                "Location Category",
                dropna=False,
            )
            .size()
            .reset_index(name="Location Count")
            .sort_values(
                "Location Count",
                ascending=False,
            )
        )

    possible_capped_df = search_df.copy()

    if not possible_capped_df.empty:
        possible_capped_df = possible_capped_df[
            possible_capped_df["Possible Truncation"] == True
        ]

    methodology_df = pd.DataFrame(
        {
            "Item": [
                "Scope",
                "Source",
                "Search method",
                "Duplicate removal",
                "Truncation rule",
                "Location coverage",
                "Country field",
                "County / state / postal fields",
            ],
            "Description": [
                "North America Cat dealer-locator results",
                API_URL,
                (
                    "North America six-degree grid with adaptive "
                    "subdivision in dense areas"
                ),
                "Cat location ID",
                (
                    "Cells are divided when totalHits reaches "
                    "the API result limit"
                ),
                (
                    "Includes branches, rentals, authorized service "
                    "locations, engine locations, and other returned "
                    "location types"
                ),
                (
                    "Initially parsed from the final component of "
                    "Cat's address"
                ),
                (
                    "Left blank because global address formats vary; "
                    "latitude and longitude should be used for mapping"
                ),
            ],
        }
    )

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl",
    ) as writer:

        dealers_df.to_excel(
            writer,
            sheet_name="All Cat Locations",
            index=False,
        )

        country_summary_df.to_excel(
            writer,
            sheet_name="Country Summary",
            index=False,
        )

        category_summary_df.to_excel(
            writer,
            sheet_name="Category Summary",
            index=False,
        )

        search_df.to_excel(
            writer,
            sheet_name="Search Coverage",
            index=False,
        )

        possible_capped_df.to_excel(
            writer,
            sheet_name="Possible Capped Searches",
            index=False,
        )

        methodology_df.to_excel(
            writer,
            sheet_name="Methodology",
            index=False,
        )

        for worksheet in writer.book.worksheets:
            format_excel_sheet(worksheet)

    print()
    print(f"Excel file created: {OUTPUT_FILE.resolve()}")
    print(f"Unique Cat locations: {len(dealers_df):,}")


# ============================================================
# MAIN COLLECTION PROCESS
# ============================================================

def main():
    dealers_by_id, pending_cells, search_log = load_checkpoint()

    completed_requests = len(search_log)
    requests_since_checkpoint = 0

    print(f"Initial pending cells: {len(pending_cells):,}")
    print("Starting North America Cat location collection.")
    print("Press Ctrl+C to stop safely and resume later.")
    print()

    try:
        start_browser_session()
        print("Browser session established.")
    except Exception as error:
        print(f"Could not establish browser session: {error}")
        print("Continuing with direct HTTPS requests.")

    try:
        while pending_cells:
            cell = pending_cells.pop()

            center_lat, center_lon = cell_center(cell)
            radius_km = cell_radius_km(cell)

            try:
                data, request_url = request_dealers(
                    center_lat,
                    center_lon,
                    radius_km,
                )

                hits = data.get("hits") or []
                total_hits = data.get("totalHits")

                if total_hits is None:
                    total_hits = len(hits)

                returned_hits = len(hits)

                possible_truncation = (
                    total_hits >= RESULT_LIMIT
                    or total_hits > returned_hits
                    or returned_hits >= RESULT_LIMIT
                )

                can_split = cell_size(cell) > MIN_CELL_SIZE

                for dealer in hits:
                    location_id = dealer.get("id")

                    if location_id is not None and is_in_north_america(dealer):
                        dealers_by_id[str(location_id)] = dealer

                search_log.append(
                    {
                        "Search Latitude": center_lat,
                        "Search Longitude": center_lon,
                        "Radius KM": radius_km,
                        "Minimum Latitude": cell["min_lat"],
                        "Maximum Latitude": cell["max_lat"],
                        "Minimum Longitude": cell["min_lon"],
                        "Maximum Longitude": cell["max_lon"],
                        "Depth": cell["depth"],
                        "Total Hits": total_hits,
                        "Returned Hits": returned_hits,
                        "Possible Truncation": possible_truncation,
                        "Was Split": (
                            possible_truncation and can_split
                        ),
                        "Request URL": request_url,
                        "Error": None,
                    }
                )

                if possible_truncation and can_split:
                    pending_cells.extend(split_cell(cell))

                completed_requests += 1
                requests_since_checkpoint += 1

                print(
                    f"Requests: {completed_requests:,} | "
                    f"Pending: {len(pending_cells):,} | "
                    f"Returned: {returned_hits:,} | "
                    f"Unique locations: {len(dealers_by_id):,} | "
                    f"Depth: {cell['depth']}"
                )

            except Exception as error:
                search_log.append(
                    {
                        "Search Latitude": center_lat,
                        "Search Longitude": center_lon,
                        "Radius KM": radius_km,
                        "Minimum Latitude": cell["min_lat"],
                        "Maximum Latitude": cell["max_lat"],
                        "Minimum Longitude": cell["min_lon"],
                        "Maximum Longitude": cell["max_lon"],
                        "Depth": cell["depth"],
                        "Total Hits": None,
                        "Returned Hits": None,
                        "Possible Truncation": None,
                        "Was Split": False,
                        "Request URL": None,
                        "Error": str(error),
                    }
                )

                print(
                    f"Permanent error at "
                    f"{center_lat:.4f}, {center_lon:.4f}: {error}"
                )

            if requests_since_checkpoint >= 25:
                save_checkpoint(
                    dealers_by_id,
                    pending_cells,
                    search_log,
                )

                requests_since_checkpoint = 0

            time.sleep(REQUEST_DELAY_SECONDS)

    except KeyboardInterrupt:
        print()
        print("Collection stopped by user.")

        stop_browser_session()
        save_checkpoint(
            dealers_by_id,
            pending_cells,
            search_log,
        )

        export_excel(
            dealers_by_id,
            search_log,
        )

        print("Progress was saved. Run the script again to resume.")
        return

    stop_browser_session()
    save_checkpoint(
        dealers_by_id,
        pending_cells,
        search_log,
    )

    export_excel(
        dealers_by_id,
        search_log,
    )

    print("North America collection completed.")


if __name__ == "__main__":
    main()