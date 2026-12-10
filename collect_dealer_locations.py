import re
import time
from html import unescape
from pathlib import Path
from urllib.parse import urlencode

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


OUTPUT_FILE = Path(__file__).with_name("Dealer_Locations.xlsx")
CAT_URL = "https://www.cat.com/dealer-locator/api/dealers"
DEERE_API = "https://dealerlocatorapi.deere.com/api/gdl-service"
KUBOTA_URL = "https://www.kubotausa.com/find-a-dealer"
KUBOTA_CANADA_URL = "https://www.kubota.ca/find-a-dealer"
ARCGIS_GEOCODER_URL = (
    "https://geocode.arcgis.com/arcgis/rest/services/World/GeocodeServer"
)
KUBOTA_INDEX_URL = (
    "https://s66vlp7iqv-dsn.algolia.net/1/indexes/"
    "prod_live_kubota_usa_global_index/query"
)
KUBOTA_APP_ID = "S66VLP7IQV"
KUBOTA_SEARCH_KEY = "f3e17621613685e855a85786466f8190"
KUBOTA_STATES = (
    "AL AK AZ AR CA CO CT DE FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN "
    "MS MO MT NE NV NH NJ NM NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA "
    "WA WV WI WY"
).split()
FIELDS = [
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
PRODUCT_CATEGORIES = (
    "Compact Track Loader",
    "Skid Steer Loader",
    "Mini Excavator",
    "Sub-Compact Tractor",
    "Compact Tractor",
    "Utility Tractor",
    "Zero Turn Mower",
    "Forklift",
    "Power Generator",
    "Light Tower",
    "Portable Air Compressor",
    "Heavy Excavator",
    "Mini Track Loader",
    "Compact Wheel Loader",
    "Telehandler",
    "UTV",
    "Light Compaction",
    "Backhoe Loaders",
    "Attachments",
)

# Regional search origins used for John Deere. Cat uses adaptive grid coverage.
SEARCH_ORIGINS = [
    ("US", "New York, NY", 40.713, -74.006),
    ("US", "Boston, MA", 42.360, -71.059),
    ("US", "Philadelphia, PA", 39.953, -75.163),
    ("US", "Washington, DC", 38.907, -77.037),
    ("US", "Albany, NY", 42.653, -73.757),
    ("US", "Buffalo, NY", 42.886, -78.878),
    ("US", "Cleveland, OH", 41.499, -81.694),
    ("US", "Columbus, OH", 39.961, -82.999),
    ("US", "Pittsburgh, PA", 40.441, -80.000),
    ("US", "Indianapolis, IN", 39.768, -86.158),
    ("US", "Cincinnati, OH", 39.103, -84.512),
    ("US", "Louisville, KY", 38.253, -85.759),
    ("US", "Charlotte, NC", 35.228, -80.843),
    ("US", "Atlanta, GA", 33.749, -84.388),
    ("US", "Miami, FL", 25.762, -80.192),
    ("US", "Tampa, FL", 27.951, -82.458),
    ("US", "Nashville, TN", 36.163, -86.782),
    ("US", "Birmingham, AL", 33.519, -86.810),
    ("US", "Jackson, MS", 32.299, -90.185),
    ("US", "Charleston, WV", 38.350, -81.633),
    ("US", "Richmond, VA", 37.541, -77.436),
    ("US", "Chicago, IL", 41.878, -87.630),
    ("US", "Detroit, MI", 42.331, -83.046),
    ("US", "Minneapolis, MN", 44.978, -93.265),
    ("US", "St. Louis, MO", 38.627, -90.199),
    ("US", "Kansas City, MO", 39.100, -94.578),
    ("US", "Omaha, NE", 41.257, -95.995),
    ("US", "Des Moines, IA", 41.586, -93.625),
    ("US", "Fargo, ND", 46.878, -96.789),
    ("US", "Rapid City, SD", 44.081, -103.231),
    ("US", "Billings, MT", 45.783, -108.501),
    ("US", "Oklahoma City, OK", 35.468, -97.516),
    ("US", "Dallas, TX", 32.777, -96.797),
    ("US", "Houston, TX", 29.760, -95.370),
    ("US", "San Antonio, TX", 29.425, -98.494),
    ("US", "Corpus Christi, TX", 27.801, -97.397),
    ("US", "El Paso, TX", 31.761, -106.485),
    ("US", "Denver, CO", 39.739, -104.990),
    ("US", "Phoenix, AZ", 33.448, -112.074),
    ("US", "Las Vegas, NV", 36.170, -115.140),
    ("US", "Salt Lake City, UT", 40.761, -111.891),
    ("US", "Boise, ID", 43.616, -116.202),
    ("US", "Albuquerque, NM", 35.085, -106.651),
    ("US", "Los Angeles, CA", 34.052, -118.244),
    ("US", "San Diego, CA", 32.716, -117.161),
    ("US", "Sacramento, CA", 38.582, -121.494),
    ("US", "Fresno, CA", 36.737, -119.787),
    ("US", "San Francisco, CA", 37.775, -122.419),
    ("US", "Portland, OR", 45.516, -122.679),
    ("US", "Seattle, WA", 47.606, -122.332),
    ("US", "Spokane, WA", 47.658, -117.426),
    ("US", "Anchorage, AK", 61.218, -149.900),
    ("US", "Honolulu, HI", 21.307, -157.858),
    ("CA", "Vancouver, BC", 49.283, -123.121),
    ("CA", "Calgary, AB", 51.045, -114.057),
    ("CA", "Edmonton, AB", 53.546, -113.494),
    ("CA", "Saskatoon, SK", 52.134, -106.647),
    ("CA", "Regina, SK", 50.445, -104.618),
    ("CA", "Winnipeg, MB", 49.895, -97.139),
    ("CA", "Toronto, ON", 43.653, -79.383),
    ("CA", "London, ON", 42.984, -81.245),
    ("CA", "Thunder Bay, ON", 48.381, -89.247),
    ("CA", "Ottawa, ON", 45.421, -75.697),
    ("CA", "Windsor, ON", 42.315, -83.037),
    ("CA", "Montreal, QC", 45.502, -73.567),
    ("CA", "Quebec City, QC", 46.814, -71.208),
    ("CA", "Halifax, NS", 44.648, -63.575),
    ("CA", "Moncton, NB", 46.088, -64.778),
    ("CA", "St. John's, NL", 47.562, -52.713),
    ("CA", "Whitehorse, YT", 60.721, -135.057),
    ("CA", "Yellowknife, NT", 62.454, -114.372),
    ("MX", "Tijuana, Baja California", 32.514, -117.038),
    ("MX", "Hermosillo, Sonora", 29.073, -110.956),
    ("MX", "Chihuahua, Chihuahua", 28.633, -106.069),
    ("MX", "Monterrey, Nuevo Leon", 25.686, -100.316),
    ("MX", "Guadalajara, Jalisco", 20.660, -103.350),
    ("MX", "Leon, Guanajuato", 21.122, -101.685),
    ("MX", "Mexico City, Mexico City", 19.433, -99.133),
    ("MX", "Puebla, Puebla", 19.041, -98.206),
    ("MX", "Queretaro, Queretaro", 20.588, -100.389),
    ("MX", "San Luis Potosi, San Luis Potosi", 22.157, -100.986),
    ("MX", "Torreon, Coahuila", 25.542, -103.406),
    ("MX", "Culiacan, Sinaloa", 24.809, -107.395),
    ("MX", "Veracruz, Veracruz", 19.174, -96.134),
    ("MX", "Oaxaca, Oaxaca", 17.073, -96.727),
    ("MX", "Merida, Yucatan", 20.968, -89.592),
]
KUBOTA_CANADA_EXTRA_ORIGINS = [
    ("Victoria, BC", 48.4284, -123.3656),
    ("Nanaimo, BC", 49.1659, -123.9401),
    ("Kamloops, BC", 50.6745, -120.3273),
    ("Kelowna, BC", 49.8880, -119.4960),
    ("Prince George, BC", 53.9171, -122.7497),
    ("Fort St. John, BC", 56.2524, -120.8464),
    ("Red Deer, AB", 52.2681, -113.8112),
    ("Lethbridge, AB", 49.6956, -112.8451),
    ("Medicine Hat, AB", 50.0417, -110.6770),
    ("Grande Prairie, AB", 55.1707, -118.7947),
    ("Prince Albert, SK", 53.2033, -105.7531),
    ("Moose Jaw, SK", 50.3934, -105.5519),
    ("Swift Current, SK", 50.2851, -107.7972),
    ("Brandon, MB", 49.8485, -99.9501),
    ("Dauphin, MB", 51.1494, -100.0401),
    ("Sault Ste. Marie, ON", 46.5219, -84.3461),
    ("Sudbury, ON", 46.4917, -80.9930),
    ("North Bay, ON", 46.3091, -79.4608),
    ("Barrie, ON", 44.3894, -79.6903),
    ("Kingston, ON", 44.2312, -76.4860),
    ("Belleville, ON", 44.1628, -77.3832),
    ("Peterborough, ON", 44.3091, -78.3197),
    ("Timmins, ON", 48.4758, -81.3305),
    ("Sherbrooke, QC", 45.4042, -71.8929),
    ("Trois-Rivieres, QC", 46.3432, -72.5432),
    ("Saguenay, QC", 48.4280, -71.0686),
    ("Rimouski, QC", 48.4488, -68.5239),
    ("Rouyn-Noranda, QC", 48.2366, -79.0231),
    ("Drummondville, QC", 45.8834, -72.4824),
    ("Sydney, NS", 46.1368, -60.1942),
    ("Charlottetown, PE", 46.2382, -63.1311),
    ("Corner Brook, NL", 48.9500, -57.9520),
    ("Iqaluit, NU", 63.7467, -68.5170),
]

COUNTRY_NAMES = {"US": "United States", "CA": "Canada", "MX": "Mexico"}
MEXICO_STATE_NAMES = {
    "AGS": "Aguascalientes",
    "BC": "Baja California",
    "BCS": "Baja California Sur",
    "CAMP": "Campeche",
    "CMP": "Campeche",
    "CHH": "Chihuahua",
    "CHI": "Chihuahua",
    "CHIS": "Chiapas",
    "COA": "Coahuila",
    "COL": "Colima",
    "DF": "Mexico City",
    "DGO": "Durango",
    "GRO": "Guerrero",
    "GTO": "Guanajuato",
    "HGO": "Hidalgo",
    "JAL": "Jalisco",
    "MEX": "Mexico",
    "MIC": "Michoacan",
    "MICH": "Michoacan",
    "MCH": "Michoacan",
    "MOR": "Morelos",
    "NAY": "Nayarit",
    "NL": "Nuevo Leon",
    "NLE": "Nuevo Leon",
    "OAX": "Oaxaca",
    "PUE": "Puebla",
    "QRO": "Queretaro",
    "QROO": "Quintana Roo",
    "SIN": "Sinaloa",
    "SLP": "San Luis Potosi",
    "SON": "Sonora",
    "TAB": "Tabasco",
    "TAM": "Tamaulipas",
    "TMS": "Tamaulipas",
    "TLX": "Tlaxcala",
    "VER": "Veracruz",
    "YUC": "Yucatan",
    "ZAC": "Zacatecas",
}
STATE_NAMES = {
    "AL": "Alabama", "AK": "Alaska", "AZ": "Arizona", "AR": "Arkansas",
    "CA": "California", "CO": "Colorado", "CT": "Connecticut",
    "DE": "Delaware", "FL": "Florida", "GA": "Georgia", "HI": "Hawaii",
    "ID": "Idaho", "IL": "Illinois", "IN": "Indiana", "IA": "Iowa",
    "KS": "Kansas", "KY": "Kentucky", "LA": "Louisiana", "ME": "Maine",
    "MD": "Maryland", "MA": "Massachusetts", "MI": "Michigan",
    "MN": "Minnesota", "MS": "Mississippi", "MO": "Missouri",
    "MT": "Montana", "NE": "Nebraska", "NV": "Nevada",
    "NH": "New Hampshire", "NJ": "New Jersey", "NM": "New Mexico",
    "NY": "New York", "NC": "North Carolina", "ND": "North Dakota",
    "OH": "Ohio", "OK": "Oklahoma", "OR": "Oregon", "PA": "Pennsylvania",
    "RI": "Rhode Island", "SC": "South Carolina", "SD": "South Dakota",
    "TN": "Tennessee", "TX": "Texas", "UT": "Utah", "VT": "Vermont",
    "VA": "Virginia", "WA": "Washington", "WV": "West Virginia",
    "WI": "Wisconsin", "WY": "Wyoming", "DC": "District of Columbia",
    "AB": "Alberta", "BC": "British Columbia", "MB": "Manitoba",
    "NB": "New Brunswick", "NL": "Newfoundland and Labrador",
    "NS": "Nova Scotia", "NT": "Northwest Territories",
    "NU": "Nunavut", "ON": "Ontario", "PE": "Prince Edward Island",
    "QC": "Quebec", "SK": "Saskatchewan", "YT": "Yukon",
}

def clean(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", unescape(str(value))).strip(" ,\n")


def country_name(value):
    value = clean(value)
    aliases = {
        "USA": "United States",
        "U.S.A.": "United States",
        "United States of America": "United States",
        "US": "United States",
        "CA": "Canada",
        "MX": "Mexico",
        "México": "Mexico",
        "MÉXICO": "Mexico",
    }
    return aliases.get(value, value)


def normalized_region(value, country=""):
    value = clean(value)
    if country_name(country) == "Mexico":
        mexico_region = {
            "CIUDAD DE MEXICO": "Mexico City",
            "ESTADO DE MÉXICO": "Mexico",
            "ESTADO DE MEXICO": "Mexico",
            "MEXICO": "Mexico",
            "MÉXICO": "Mexico",
            "SAN LUIS POTOSÍ": "San Luis Potosi",
        }
        if value.upper() in MEXICO_STATE_NAMES:
            return MEXICO_STATE_NAMES[value.upper()]
        if value.upper() in mexico_region:
            return mexico_region[value.upper()]
    if value.upper() in STATE_NAMES:
        return STATE_NAMES[value.upper()]
    known_names = {name.upper(): name for name in STATE_NAMES.values()}
    return known_names.get(value.upper(), value.title())


def normalized_products(products):
    categories = set()
    source_categories = set()
    for product in clean(products).split(";"):
        source_name = product.strip()
        text = source_name.casefold()
        mapped_categories = set()
        if "skid steer" in text or "skid-steer" in text:
            mapped_categories.add("Skid Steer Loader")
        if "mini track loader" in text or "stand-on compact loader" in text:
            mapped_categories.add("Mini Track Loader")
        if "compact track loader" in text or (
            "track loader" in text
            and "mini track loader" not in text
            and "stand-on compact loader" not in text
        ):
            mapped_categories.add("Compact Track Loader")
        if "mini excavator" in text or "compact excavator" in text:
            mapped_categories.add("Mini Excavator")
        elif "excavator" in text:
            mapped_categories.add("Heavy Excavator")
        if any(term in text for term in ("sub-compact", "sub compact", "subcompact")):
            mapped_categories.add("Sub-Compact Tractor")
        elif "compact" in text and "tractor" in text:
            mapped_categories.add("Compact Tractor")
        if "utility tractor" in text or ("tractor" in text and "> utility" in text):
            mapped_categories.add("Utility Tractor")
        if "zero-turn" in text or "zero turn" in text:
            mapped_categories.add("Zero Turn Mower")
        if "forklift" in text:
            mapped_categories.add("Forklift")
        if "generator" in text or "electric power generation" in text:
            mapped_categories.add("Power Generator")
        if "light tower" in text:
            mapped_categories.add("Light Tower")
        if "air compressor" in text or "portable compressor" in text:
            mapped_categories.add("Portable Air Compressor")
        if "wheel loader" in text:
            mapped_categories.add("Compact Wheel Loader")
        if "telehandler" in text or "telescopic handler" in text:
            mapped_categories.add("Telehandler")
        if re.search(r"\butv\b", text) or "utility vehicle" in text or "side-by-side" in text:
            mapped_categories.add("UTV")
        if "light compaction" in text or "light compactor" in text:
            mapped_categories.add("Light Compaction")
        if "backhoe" in text or re.search(r"\btlb\b", text):
            mapped_categories.add("Backhoe Loaders")
        if "attachment" in text or "bucket" in text:
            mapped_categories.add("Attachments")
        if mapped_categories:
            categories.update(mapped_categories)
        elif source_name:
            source_categories.add(source_name)

    ordered_categories = [
        category for category in PRODUCT_CATEGORIES if category in categories
    ]
    ordered_categories.extend(
        sorted(source_categories, key=str.casefold)
    )
    return "; ".join(ordered_categories)


def make_row(
    manufacturer,
    name,
    address,
    city="",
    county="",
    region="",
    country="",
    postal="",
    latitude=None,
    longitude=None,
    products="",
):
    country = country_name(country)
    return {
        "Manufacturer": manufacturer,
        "Other Manufacturers": "",
        "Dealer Name": clean(name),
        "Address": clean(address),
        "City": clean(city).title(),
        "County": clean(county).title(),
        "State/Province": normalized_region(region, country),
        "Country": country_name(country),
        "ZIP/Postal Code": clean(postal).upper(),
        "Latitude": number_or_none(latitude),
        "Longitude": number_or_none(longitude),
        "Products": normalized_products(products),
    }


def number_or_none(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def parse_address_parts(address, country_hint=""):
    text = clean(address)
    country = country_name(country_hint)
    parts = [clean(part) for part in str(address or "").split(",") if clean(part)]
    if parts and country_name(parts[-1]) in {"United States", "Canada", "Mexico"}:
        country = country_name(parts.pop())

    postal_source = " ".join(parts[1:]) if len(parts) > 1 else text
    postal_match = re.search(
        r"\b(\d{5}(?:-\d{4})?|[A-Z]\d[A-Z][ -]?\d[A-Z]\d)\b",
        postal_source,
        re.IGNORECASE,
    )
    postal = postal_match.group(1).upper() if postal_match else ""
    region = ""
    city = ""

    street = parts[0] if parts else text
    if len(parts) >= 3:
        final_line = parts[-1]
        match = re.match(
            r"^(?P<city>.+?)\s+(?P<region>[A-Z]{2,3})\s+"
            r"(?P<postal>\d{5}(?:-\d{4})?|[A-Z]\d[A-Z][ -]?\d[A-Z]\d)$",
            final_line,
            re.IGNORECASE,
        )
        if match:
            street = ", ".join(parts[:-1])
            city = match.group("city")
            region = normalized_region(match.group("region"), country)
            postal = postal or match.group("postal").upper()
        elif len(parts) >= 4:
            city = parts[-3]
            region = normalized_region(parts[-2], country)
        elif len(parts) == 3:
            candidate_region = normalized_region(parts[-1], country)
            known_regions = set(STATE_NAMES.values()) | set(
                MEXICO_STATE_NAMES.values()
            ) | {"Mexico City"}
            if candidate_region in known_regions:
                street = parts[0]
                city = parts[-2]
                region = candidate_region
    elif len(parts) == 2:
        location = parts[-1]
        match = re.match(
            r"^(?P<city>.+?)\s+(?P<region>[A-Z]{2,3})\s+"
            r"(?P<postal>\d{5}(?:-\d{4})?|[A-Z]\d[A-Z][ -]?\d[A-Z]\d)$",
            location,
            re.IGNORECASE,
        )
        if match:
            city = match.group("city")
            region = normalized_region(match.group("region"), country)
            postal = postal or match.group("postal").upper()
        else:
            city = location

    if country == "Mexico" and not region and parts:
        candidate_region = normalized_region(parts[-1], country)
        if candidate_region in set(MEXICO_STATE_NAMES.values()) | {"Mexico City"}:
            region = candidate_region
            if city == parts[-1]:
                city = ""
            if not city and len(parts) >= 3:
                city = parts[-2]

    return street, city, region, country, postal


def browser_json(page, url, method="GET", body=None, headers=None):
    response = page.evaluate(
        """async ({url, method, body, headers}) => {
            const response = await fetch(url, {
                method,
                headers,
                body: body === null ? undefined : JSON.stringify(body),
                credentials: 'same-origin'
            });
            const text = await response.text();
            if (!response.ok) {
                throw new Error(`HTTP ${response.status}: ${text.slice(0, 300)}`);
            }
            try {
                return JSON.parse(text);
            } catch {
                throw new Error(`Expected JSON from ${url}: ${text.slice(0, 200)}`);
            }
        }""",
        {
            "url": url,
            "method": method,
            "body": body,
            "headers": headers or {"Accept": "application/json"},
        },
    )
    return response


def cat_search_grid(page):
    bounds = (7.0, 83.0, -170.0, -50.0)
    stack = []
    step = 6.0
    lat = bounds[0]
    while lat < bounds[1]:
        lon = bounds[2]
        while lon < bounds[3]:
            stack.append((lat, min(lat + step, bounds[1]), lon, min(lon + step, bounds[3])))
            lon += step
        lat += step

    found = {}
    while stack:
        min_lat, max_lat, min_lon, max_lon = stack.pop()
        lat = (min_lat + max_lat) / 2
        lon = (min_lon + max_lon) / 2
        radius_km = max(max_lat - min_lat, max_lon - min_lon) * 80.0
        url = CAT_URL + "?" + urlencode(
            {"lat": lat, "lon": lon, "distance": radius_km, "size": 100}
        )
        data = browser_json(page, url)
        hits = data.get("hits") or []
        total = int(data.get("totalHits") or len(hits))
        for dealer in hits:
            if dealer.get("id") is not None:
                found[str(dealer["id"])] = dealer

        if total >= 100 and max(max_lat - min_lat, max_lon - min_lon) > 0.2:
            mid_lat = (min_lat + max_lat) / 2
            mid_lon = (min_lon + max_lon) / 2
            stack.extend(
                [
                    (min_lat, mid_lat, min_lon, mid_lon),
                    (min_lat, mid_lat, mid_lon, max_lon),
                    (mid_lat, max_lat, min_lon, mid_lon),
                    (mid_lat, max_lat, mid_lon, max_lon),
                ]
            )
        time.sleep(0.15)

    rows = []
    for dealer in found.values():
        address = dealer.get("address", "")
        street, city, region, country, postal = parse_address_parts(address)
        if country not in COUNTRY_NAMES.values():
            continue
        rows.append(
            make_row(
                "Caterpillar",
                dealer.get("name") or dealer.get("dealer_name"),
                street,
                city or dealer.get("city"),
                region=region,
                country=country,
                postal=postal,
                latitude=dealer.get("lat"),
                longitude=dealer.get("lon"),
                products="; ".join(dealer.get("product_divisions") or []),
            )
        )
    print(f"Caterpillar: {len(rows):,} locations")
    return rows


def deere_industries(page, country_code):
    return browser_json(
        page,
        f"{DEERE_API}/industries?"
        + urlencode(
            {
                "locale": "en_US",
                "countryCode": country_code,
                "brand": "Johndeere",
            }
        ),
    )


def deere_locations(page, country_code, latitude, longitude, industry):
    payload = {
        "industryId": str(industry.get("id")),
        "countryCode": country_code,
        "brand": "Johndeere",
        "equipmentName": industry.get("name") or "SelectedEquipmentName",
        "equipmentId": industry.get("industryProductGroupId") or industry.get("id"),
        "locale": "en_US",
        "allIndustriesSelected": False,
        "latitude": latitude,
        "longitude": longitude,
        "radius": "250 MI",
        "showNonDeereDealer": False,
    }
    data = browser_json(
        page,
        f"{DEERE_API}/gdl/dealersByIndustry",
        method="POST",
        body=payload,
        headers={"Accept": "application/json", "Content-Type": "application/json"},
    )
    return data.get("location") or []


def deere_search(page):
    found = {}
    for country_code in ("US", "CA", "MX"):
        industries = deere_industries(page, country_code)
        if not industries:
            print(f"John Deere: no industries returned for {country_code}")
            continue
        origins = [item for item in SEARCH_ORIGINS if item[0] == country_code]
        for _, _, latitude, longitude in origins:
            for industry in industries:
                for dealer in deere_locations(
                    page, country_code, latitude, longitude, industry
                ):
                    key = clean(dealer.get("locationId")) or "|".join(
                        map(
                            str,
                            (
                                dealer.get("accountLegalName"),
                                dealer.get("latitude"),
                                dealer.get("longitude"),
                            ),
                        )
                    )
                    if key not in found:
                        found[key] = (dealer, set(), country_code)
                    found[key][1].add(industry.get("name", ""))
                time.sleep(0.1)

    rows = []
    for dealer, industry_names, country_code in found.values():
        address = ", ".join(dealer.get("formattedAddress") or [])
        street, city, region, country, postal = parse_address_parts(
            address, dealer.get("countryCode") or COUNTRY_NAMES[country_code]
        )
        rows.append(
            make_row(
                "John Deere",
                dealer.get("locationName") or dealer.get("accountLegalName"),
                street,
                city,
                region=region,
                country=country,
                postal=postal,
                latitude=dealer.get("latitude"),
                longitude=dealer.get("longitude"),
                products="; ".join(sorted(filter(None, industry_names))),
            )
        )
    print(f"John Deere: {len(rows):,} locations")
    return rows


def kubota_search(page):
    page.goto(KUBOTA_URL, wait_until="domcontentloaded", timeout=60_000)
    headers = {
        "Accept": "application/json",
        "Content-Type": "application/json",
        "x-algolia-api-key": KUBOTA_SEARCH_KEY,
        "x-algolia-application-id": KUBOTA_APP_ID,
    }
    attributes = [
        "dealer_id",
        "dealer_name",
        "title",
        "street",
        "city",
        "state",
        "zip",
        "county",
        "_geoloc",
        "hierarchical_categories",
        "post_type",
    ]

    def search(filters, page_number=0):
        body = {
            "query": "",
            "filters": filters,
            "hitsPerPage": 250,
            "page": page_number,
            "attributesToRetrieve": attributes,
        }
        return browser_json(
            page,
            KUBOTA_INDEX_URL,
            method="POST",
            body=body,
            headers=headers,
        )

    queries = [("post_type:dealer", None)]
    queries.extend(
        (f'post_type:dealer AND state:"{state_code}"', state_code)
        for state_code in KUBOTA_STATES
    )
    dealers = {}
    for filters, _ in queries:
        first_page = search(filters)
        pages = [first_page]
        for page_number in range(1, first_page.get("nbPages", 1)):
            pages.append(search(filters, page_number))
        for response in pages:
            for dealer in response.get("hits") or []:
                key = clean(dealer.get("dealer_id") or dealer.get("objectID"))
                if key:
                    dealers[key] = dealer

    rows = []
    for dealer in dealers.values():
        location = dealer.get("_geoloc") or {}
        product_groups = (
            (dealer.get("hierarchical_categories") or {}).get("lvl1") or []
        )
        rows.append(
            make_row(
                "Kubota",
                dealer.get("dealer_name") or dealer.get("title"),
                dealer.get("street"),
                dealer.get("city"),
                county=dealer.get("county"),
                region=dealer.get("state"),
                country="United States",
                postal=dealer.get("zip"),
                latitude=location.get("lat"),
                longitude=location.get("lng"),
                products="; ".join(product_groups),
            )
        )
    print(f"Kubota: {len(rows):,} locations from Algolia dealer index")
    return rows


def kubota_canada_search(page):
    page.goto(KUBOTA_CANADA_URL, wait_until="domcontentloaded", timeout=60_000)
    action = page.evaluate(
        """async () => {
            const script = [...document.scripts]
                .map(item => item.src)
                .find(src => src.includes('/find-a-dealer/page-'));
            if (!script) {
                throw new Error('Kubota Canada dealer-locator script was not found');
            }
            const source = await (await fetch(script)).text();
            const match = source.match(
                /createServerReference\\)?\\("([^"]+)",[^)]*"getClosestDealersLocation"\\)/
            );
            if (!match) {
                throw new Error('Kubota Canada dealer-search action was not found');
            }
            return match[1];
        }"""
    )
    origins = [
        {"name": name, "latitude": latitude, "longitude": longitude}
        for country_code, name, latitude, longitude in SEARCH_ORIGINS
        if country_code == "CA" and name != "Whitehorse, YT"
    ]
    origins.extend(
        {"name": name, "latitude": latitude, "longitude": longitude}
        for name, latitude, longitude in KUBOTA_CANADA_EXTRA_ORIGINS
    )
    dealers_by_code = {}
    failures = []
    for offset in range(0, len(origins), 8):
        batch = origins[offset : offset + 8]
        results = page.evaluate(
            """async ({origins, action}) => {
                const output = [];
                for (let i = 0; i < origins.length; i += 4) {
                    const group = origins.slice(i, i + 4);
                    output.push(...await Promise.all(group.map(async origin => {
                        try {
                            let response;
                            let text;
                            for (let attempt = 0; attempt < 3; attempt++) {
                                response = await fetch(location.href, {
                                    method: 'POST',
                                    headers: {
                                        accept: 'text/x-component',
                                        'content-type': 'text/plain;charset=UTF-8',
                                        'next-action': action
                                    },
                                    body: JSON.stringify([{
                                        latlng: `${origin.longitude} ${origin.latitude}`
                                    }])
                                });
                                text = await response.text();
                                if (response.ok || response.status < 500) break;
                                await new Promise(resolve =>
                                    setTimeout(resolve, 500 * (attempt + 1))
                                );
                            }
                            if (!response.ok) {
                                throw new Error(
                                    `HTTP ${response.status}: ${text.slice(0, 120)}`
                                );
                            }
                            const dataLine = text.split('\\n').find(line =>
                                /^\\d+:\\[/.test(line)
                            );
                            if (!dataLine) {
                                throw new Error(`No dealer data: ${text.slice(0, 120)}`);
                            }
                            return {
                                name: origin.name,
                                dealers: JSON.parse(
                                    dataLine.slice(dataLine.indexOf(':') + 1)
                                )
                            };
                        } catch (error) {
                            return {name: origin.name, error: String(error)};
                        }
                    })));
                }
                return output;
            }""",
            {"origins": batch, "action": action},
        )
        for result in results:
            if result.get("error"):
                failures.append((result["name"], result["error"]))
                continue
            for dealer in result["dealers"]:
                code = clean(dealer.get("DEALER_CODE"))
                if code:
                    dealers_by_code[code] = dealer
        print(
            f"Kubota Canada: searched {min(offset + len(batch), len(origins)):,} "
            f"of {len(origins):,} regional origins"
        )
    if failures:
        print(
            f"Warning: Kubota Canada search failed for {len(failures):,} origins; "
            f"first failure: {failures[0][0]} ({failures[0][1]})"
        )

    rows = []
    for dealer in dealers_by_code.values():
        address = " ".join(
            filter(
                None,
                (
                    clean(dealer.get("DEALER_ADDRESS_1")),
                    clean(dealer.get("DEALER_ADDRESS_2")),
                ),
            )
        )
        rows.append(
            make_row(
                "Kubota",
                dealer.get("DEALER_NAME"),
                address,
                dealer.get("DEALER_CITY"),
                county=dealer.get("DEALER_COUNTY"),
                region=dealer.get("DEALER_PROV"),
                country="Canada",
                postal=dealer.get("DEALER_POSTAL_CODE"),
                latitude=dealer.get("LATITUDE"),
                longitude=dealer.get("LONGITUDE"),
            )
        )
    print(f"Kubota Canada: {len(rows):,} unique locations")
    return rows


def geocode_missing(page, rows):
    geocoded = 0
    for row in rows:
        if row["Latitude"] is not None and row["Longitude"] is not None:
            continue
        query = ", ".join(
            part
            for part in (
                row["Address"],
                row["City"],
                row["State/Province"],
                row["Country"],
                row["ZIP/Postal Code"],
            )
            if part
        )
        if not query:
            raise RuntimeError(
                f"Cannot geocode {row['Manufacturer']} dealer without an address"
            )
        url = ARCGIS_GEOCODER_URL + "/findAddressCandidates?" + urlencode(
            {
                "SingleLine": query,
                "f": "json",
                "outFields": "Subregion,City,Region,Postal,CntryName",
                "maxLocations": 1,
                "outSR": 4326,
            }
        )
        response = browser_json(page, url)
        candidates = response.get("candidates") or []
        if not candidates:
            raise RuntimeError(f"Address geocoding found no match for {query!r}")

        candidate = candidates[0]
        location = candidate.get("location") or {}
        row["Latitude"] = number_or_none(location.get("y"))
        row["Longitude"] = number_or_none(location.get("x"))
        if row["Latitude"] is None or row["Longitude"] is None:
            raise RuntimeError(f"Address geocoding returned no coordinates for {query!r}")

        address = candidate.get("address") or {}
        row["City"] = row["City"] or clean(address.get("City")).title()
        row["Country"] = row["Country"] or country_name(address.get("CntryName"))
        row["State/Province"] = row["State/Province"] or normalized_region(
            address.get("Region"), row["Country"]
        )
        geocoded += 1
    if geocoded:
        print(f"Generated coordinates for {geocoded} dealer locations")

    for row in rows:
        if row["State/Province"] or row["Latitude"] is None or row["Longitude"] is None:
            continue
        url = ARCGIS_GEOCODER_URL + "/reverseGeocode?" + urlencode(
            {
                "location": f"{row['Longitude']},{row['Latitude']}",
                "f": "json",
            }
        )
        response = browser_json(page, url)
        address = response.get("address") or {}
        region = normalized_region(
            address.get("Region") or address.get("RegionAbbr"), row["Country"]
        )
        if region:
            row["State/Province"] = region
        else:
            print(
                f"Warning: no state/province found for "
                f"{row['Manufacturer']} dealer {row['Dealer Name']}"
            )


def fill_counties(page, rows):
    rows_by_point = {}
    for row in rows:
        if row["County"] or row["Latitude"] is None or row["Longitude"] is None:
            continue
        key = f"{row['Latitude']:.5f},{row['Longitude']:.5f}"
        rows_by_point.setdefault(key, []).append(row)

    points = []
    for key in rows_by_point:
        latitude, longitude = map(float, key.split(","))
        points.append({"key": key, "latitude": latitude, "longitude": longitude})

    county_count = 0
    failures = []
    for offset in range(0, len(points), 250):
        batch = points[offset : offset + 250]
        results = page.evaluate(
            """async points => {
                const output = [];
                for (let i = 0; i < points.length; i += 8) {
                    const group = points.slice(i, i + 8);
                    output.push(...await Promise.all(group.map(async point => {
                        const url = new URL(
                            'reverseGeocode',
                            'https://geocode.arcgis.com/arcgis/rest/services/World/GeocodeServer/'
                        );
                        url.searchParams.set(
                            'location',
                            `${point.longitude},${point.latitude}`
                        );
                        url.searchParams.set('f', 'json');
                        try {
                            let response;
                            for (let attempt = 0; attempt < 4; attempt++) {
                                response = await fetch(url);
                                if (response.ok ||
                                    response.status < 500 && response.status !== 429) {
                                    break;
                                }
                                await new Promise(resolve =>
                                    setTimeout(resolve, 500 * (attempt + 1))
                                );
                            }
                            if (!response.ok) {
                                throw new Error(`HTTP ${response.status}`);
                            }
                            const data = await response.json();
                            const address = data.address || {};
                            return {
                                key: point.key,
                                county: address.Subregion || address.District || ''
                            };
                        } catch (error) {
                            return {
                                key: point.key,
                                error: String(error)
                            };
                        }
                    })));
                }
                return output;
            }""",
            batch,
        )
        for result in results:
            if result.get("error"):
                failures.append((result["key"], result["error"]))
                continue
            county = clean(result.get("county"))
            if county:
                for row in rows_by_point[result["key"]]:
                    row["County"] = county.title()
                county_count += len(rows_by_point[result["key"]])
        print(
            f"County lookup checked {min(offset + len(batch), len(points)):,} "
            f"of {len(points):,} unique locations"
        )

    if failures:
        print(
            f"Warning: county lookup failed for {len(failures):,} unique locations; "
            f"first error: {failures[0][1]}"
        )
    print(f"County populated for {county_count:,} dealer rows")
    missing_count = sum(not row["County"] for row in rows)
    print(f"County unavailable for {missing_count:,} dealer rows")


def assign_other_manufacturers(rows):
    manufacturers_by_location = {}
    rows_by_location = {}
    for row in rows:
        address = re.sub(r"[^a-z0-9]", "", row["Address"].casefold())
        city = re.sub(r"[^a-z0-9]", "", row["City"].casefold())
        if not address or not city:
            continue
        key = (row["Country"].casefold(), city, address)
        manufacturers_by_location.setdefault(key, set()).add(row["Manufacturer"])
        rows_by_location.setdefault(key, []).append(row)

    for key, location_rows in rows_by_location.items():
        manufacturers = manufacturers_by_location[key]
        for row in location_rows:
            row["Other Manufacturers"] = "; ".join(
                sorted(manufacturers - {row["Manufacturer"]})
            )


def deduplicate(rows):
    unique = {}
    for row in rows:
        identity = (
            row["Manufacturer"].casefold(),
            row["Dealer Name"].casefold(),
            row["Address"].casefold(),
            row["City"].casefold(),
            row["Country"].casefold(),
        )
        if identity not in unique:
            unique[identity] = row
        else:
            existing = unique[identity]
            for field in FIELDS:
                if field == "Products" and existing[field] and row[field]:
                    categories = set(
                        existing[field].split("; ") + row[field].split("; ")
                    )
                    ordered_categories = [
                        category
                        for category in PRODUCT_CATEGORIES
                        if category in categories
                    ]
                    ordered_categories.extend(
                        sorted(categories - set(ordered_categories), key=str.casefold)
                    )
                    existing[field] = "; ".join(ordered_categories)
                elif not existing[field] and row[field]:
                    existing[field] = row[field]
    return list(unique.values())


def write_workbook(rows):
    all_dealers = pd.DataFrame(rows, columns=FIELDS)
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        all_dealers.to_excel(writer, sheet_name="All Dealers", index=False)
        for manufacturer, sheet in (
            ("Caterpillar", "Caterpillar"),
            ("Kubota", "Kubota"),
            ("John Deere", "John Deere"),
        ):
            all_dealers[all_dealers["Manufacturer"] == manufacturer].to_excel(
                writer, sheet_name=sheet, index=False
            )
        for worksheet in writer.book.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            for cell in worksheet[1]:
                cell.fill = PatternFill("solid", fgColor="1F4E78")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center")
            for column in worksheet.columns:
                letter = column[0].column_letter
                width = max((len(str(cell.value or "")) for cell in column[:300]), default=12)
                worksheet.column_dimensions[letter].width = min(max(width + 2, 12), 45)
    print(f"Saved {len(all_dealers):,} unique rows to {OUTPUT_FILE}")


def main():
    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=True)
            try:
                page = browser.new_page(locale="en-US")
                page.goto(
                    "https://www.cat.com/en_US/support/dealer-locator",
                    wait_until="domcontentloaded",
                    timeout=60_000,
                )
                rows = cat_search_grid(page)
                rows.extend(deere_search(page))
                rows.extend(kubota_search(page))
                rows.extend(kubota_canada_search(page))
                rows = deduplicate(rows)
                geocode_missing(page, rows)
                fill_counties(page, rows)
                assign_other_manufacturers(rows)
            finally:
                browser.close()
        write_workbook(rows)
    except (PlaywrightTimeoutError, RuntimeError) as error:
        raise SystemExit(f"Collection failed: {error}") from error


if __name__ == "__main__":
    main()
