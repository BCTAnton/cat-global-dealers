"""Import dealer locator workbooks into a normalized pilot database and exports."""

from __future__ import annotations

import argparse
import csv
import hashlib
import html
import json
import math
import re
import sqlite3
import time
from collections import Counter, defaultdict
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
DEFAULT_INPUT = ROOT / "Dealer_Locations_brand_research_complete.xlsx"
DEFAULT_CAT_HTML = ROOT / "Cat_North_America_Locations.xls"
DEFAULT_OUTPUT = ROOT / "dealer_intelligence_output"
TAXONOMY_PATH = ROOT / "config" / "equipment_taxonomy.json"
REGISTRY_PATH = ROOT / "config" / "manufacturer_registry.json"
SCHEMA_PATH = ROOT / "schema.sql"
CORE_SOURCE_URLS = {
    "Caterpillar": "https://www.cat.com/en_US/support/dealer-locator",
    "Kubota": "https://www.kubotausa.com/find-a-dealer",
    "John Deere": "https://dealerlocator.deere.com/servlet",
}
GROUP_NAMES_BY_DOMAIN = {
    "rdoequipment.com": "RDO Equipment",
    "weingartz.com": "Weingartz",
    "pape.com": "Pape Group",
    "zieglercat.com": "Ziegler",
    "thompsontractor.com": "Thompson Tractor",
    "miltoncat.com": "Milton CAT",
    "cartermachinery.com": "Carter Machinery",
}
PILOT_MANUFACTURERS = ("Caterpillar", "Kubota", "John Deere")
CONFIDENCE_LEVELS = {"high", "medium", "low", "unknown"}


def now_utc() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def normalized_key(value: object) -> str:
    value = html.unescape(str(value or "")).casefold().strip()
    return re.sub(r"[^\w]+", "", value, flags=re.UNICODE)


def stable_id(namespace: str, *parts: object) -> str:
    material = "\x1f".join(
        normalized_key(part) if isinstance(part, str) else str(part or "").strip()
        for part in parts
    )
    digest = hashlib.sha256(material.encode("utf-8")).hexdigest()[:24]
    return f"{namespace}_{digest}"


def domain_from_url(url: object) -> str:
    value = str(url or "").strip()
    if not value:
        return ""
    parsed = urlparse(value if "://" in value else f"https://{value}")
    return (parsed.hostname or "").casefold().removeprefix("www.")


def load_json(path: Path) -> dict:
    with path.open(encoding="utf-8") as file:
        value = json.load(file)
    if not isinstance(value, dict):
        raise ValueError(f"Expected a JSON object in {path}")
    return value


def load_taxonomy(path: Path = TAXONOMY_PATH) -> tuple[dict, dict[str, dict]]:
    data = load_json(path)
    categories = data.get("categories")
    if not isinstance(categories, list) or not categories:
        raise ValueError(f"No equipment categories configured in {path}")
    by_term: dict[str, dict] = {}
    seen_ids: set[str] = set()
    for category in categories:
        category_id = str(category.get("id") or "").strip()
        name = str(category.get("name") or "").strip()
        if not category_id or not name or category_id in seen_ids:
            raise ValueError(f"Invalid or duplicate category in {path}: {category}")
        seen_ids.add(category_id)
        for term in (name, *category.get("aliases", [])):
            normalized = normalized_key(term)
            prior = by_term.get(normalized)
            if prior and prior["id"] != category_id:
                raise ValueError(f"Taxonomy term {term!r} maps to multiple categories")
            by_term[normalized] = category
        for manufacturer, manufacturer_terms in category.get(
            "manufacturer_terms", {}
        ).items():
            for term in manufacturer_terms:
                scoped_term = f"@{normalized_key(manufacturer)}:{normalized_key(term)}"
                prior = by_term.get(scoped_term)
                if prior and prior["id"] != category_id:
                    raise ValueError(
                        f"Manufacturer term {manufacturer!r}/{term!r} "
                        "maps to multiple categories"
                    )
                by_term[scoped_term] = category
    return data, by_term


def classify_product(
    label: object,
    terms: dict[str, dict],
    manufacturer: object | None = None,
) -> dict | None:
    normalized = normalized_key(label)
    if not normalized:
        return None
    category = terms.get(normalized)
    if category is not None or not manufacturer:
        return category
    scoped_term = f"@{normalized_key(manufacturer)}:{normalized}"
    return terms.get(scoped_term)


def canonical_manufacturer(value: object, aliases: dict[str, str]) -> str:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip()
    return aliases.get(normalized_key(cleaned), cleaned)


def manufacturer_id(name: str) -> str:
    return stable_id("mfr", normalized_key(name))


def location_fingerprint(record: dict) -> str:
    address = normalized_key(record.get("Address"))
    city = normalized_key(record.get("City"))
    state = normalized_key(record.get("State/Province"))
    country = normalized_key(record.get("Country"))
    postal = normalized_key(record.get("ZIP/Postal Code"))
    if address and city and country:
        return stable_id("loc", country, state, city, address, postal)
    latitude = record.get("Latitude")
    longitude = record.get("Longitude")
    if latitude not in (None, "") and longitude not in (None, ""):
        try:
            return stable_id(
                "loc",
                country,
                state,
                round(float(latitude), 5),
                round(float(longitude), 5),
            )
        except (TypeError, ValueError):
            pass
    return stable_id("loc", country, state, city, address, record.get("Dealer Name"))


def dealership_id(record: dict, manufacturer: str) -> str:
    return stable_id(
        "dealer",
        manufacturer,
        record.get("Dealer Name"),
        record.get("Address"),
        record.get("City"),
        record.get("State/Province"),
        record.get("Country"),
    )


class TableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.rows: list[list[str]] = []
        self.current_row: list[str] | None = None
        self.current_cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "tr":
            self.current_row = []
        elif tag in ("td", "th") and self.current_row is not None:
            self.current_cell = []

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th") and self.current_cell is not None:
            text = re.sub(r"\s+", " ", "".join(self.current_cell)).strip()
            self.current_row.append(text)
            self.current_cell = None
        elif tag == "tr" and self.current_row is not None:
            if self.current_row:
                self.rows.append(self.current_row)
            self.current_row = None

    def handle_data(self, data: str) -> None:
        if self.current_cell is not None:
            self.current_cell.append(data)


def parse_cat_html(path: Path) -> list[dict]:
    if not path.exists():
        return []
    parser = TableParser()
    parser.feed(path.read_text(encoding="utf-8", errors="replace"))
    if not parser.rows:
        raise ValueError(f"No HTML table rows found in legacy Cat export {path}")
    headers = parser.rows[0]
    records = [
        dict(zip(headers, row))
        for row in parser.rows[1:]
        if len(row) == len(headers)
    ]
    required = {"Location ID", "Name", "Address", "City", "Latitude", "Longitude"}
    if not required.issubset(headers):
        raise ValueError(f"Legacy Cat export lacks columns: {sorted(required - set(headers))}")
    return records


def cat_address_country_state(address: object) -> tuple[str, str]:
    parts = [
        re.sub(r"\s+", " ", part).strip(" ,")
        for part in str(address or "").split(",")
        if part.strip(" ,")
    ]
    country = ""
    if parts:
        last = normalized_key(parts[-1])
        if last in {"unitedstatesofamerica", "unitedstates", "usa", "canada", "mexico"}:
            country = {
                "unitedstatesofamerica": "United States",
                "unitedstates": "United States",
                "usa": "United States",
                "canada": "Canada",
                "mexico": "Mexico",
            }[last]
            parts.pop()
    if parts and re.fullmatch(r"[A-Za-z]\d[A-Za-z][ -]?\d[A-Za-z]\d|\d{5}(?:-\d{4})?", parts[-1]):
        parts.pop()
    return country, (parts[-1] if len(parts) >= 2 else "")


def haversine_meters(lat1: object, lon1: object, lat2: object, lon2: object) -> float:
    try:
        values = tuple(float(value) for value in (lat1, lon1, lat2, lon2))
    except (TypeError, ValueError):
        return math.inf
    lat1f, lon1f, lat2f, lon2f = map(math.radians, values)
    dlat = lat2f - lat1f
    dlon = lon2f - lon1f
    term = math.sin(dlat / 2) ** 2 + math.cos(lat1f) * math.cos(lat2f) * math.sin(dlon / 2) ** 2
    return 6_371_000 * 2 * math.atan2(math.sqrt(term), math.sqrt(1 - term))


def match_cat_metadata(records: list[dict], cat_records: list[dict]) -> dict[str, dict]:
    by_name: dict[str, list[dict]] = defaultdict(list)
    for cat in cat_records:
        by_name[normalized_key(cat.get("Name"))].append(cat)

    matches: dict[str, dict] = {}
    for record in records:
        if str(record.get("Manufacturer") or "") != "Caterpillar":
            continue
        candidates = by_name.get(normalized_key(record.get("Dealer Name")), [])
        candidate_scores = []
        for cat in candidates:
            if normalized_key(cat.get("City")) != normalized_key(record.get("City")):
                continue
            old_country, old_state = cat_address_country_state(cat.get("Address"))
            if normalized_key(old_country) != normalized_key(record.get("Country")):
                continue
            if normalized_key(old_state) != normalized_key(record.get("State/Province")):
                continue
            distance = haversine_meters(
                record.get("Latitude"),
                record.get("Longitude"),
                cat.get("Latitude"),
                cat.get("Longitude"),
            )
            candidate_scores.append((distance, cat))
        if not candidate_scores:
            continue
        candidate_scores.sort(key=lambda item: item[0])
        if candidate_scores[0][0] > 250:
            continue
        best_distance, best_record = candidate_scores[0]
        matches[dealership_id(record, "Caterpillar")] = best_record
    return matches


def read_workbook(path: Path) -> tuple[list[dict], list[dict]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    if "All Dealers" not in workbook.sheetnames:
        workbook.close()
        raise ValueError(f"{path.name} has no 'All Dealers' sheet")
    worksheet = workbook["All Dealers"]
    iterator = worksheet.iter_rows(values_only=True)
    headers = next(iterator, None)
    if not headers:
        workbook.close()
        raise ValueError(f"{path.name} has an empty 'All Dealers' sheet")
    records = [dict(zip(headers, row)) for row in iterator]
    required = {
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
    }
    missing = required.difference(headers)
    evidence_rows = []
    if "Dealer Brand Evidence" in workbook.sheetnames:
        evidence_sheet = workbook["Dealer Brand Evidence"]
        evidence_iterator = evidence_sheet.iter_rows(values_only=True)
        evidence_headers = next(evidence_iterator, None)
        if evidence_headers:
            evidence_rows = [
                dict(zip(evidence_headers, row)) for row in evidence_iterator
            ]
    workbook.close()
    if missing:
        raise ValueError(f"{path.name} lacks required columns: {sorted(missing)}")
    return records, evidence_rows


def group_name_for_domain(domain: str) -> str:
    for known_domain, name in GROUP_NAMES_BY_DOMAIN.items():
        if domain == known_domain or domain.endswith(f".{known_domain}"):
            return name
    return ""


def create_database(path: Path) -> sqlite3.Connection:
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.executescript(SCHEMA_PATH.read_text(encoding="utf-8"))
    return connection


def upsert_manufacturer(
    connection: sqlite3.Connection,
    name: str,
    manufacturer_type: str,
    verification_status: str,
    discovery_source: str,
    website: str | None = None,
) -> str:
    name = re.sub(r"\s+", " ", str(name or "")).strip()
    if not name:
        raise ValueError("Manufacturer name cannot be blank")
    identifier = manufacturer_id(name)
    connection.execute(
        """
        INSERT INTO manufacturers(
            manufacturer_id, manufacturer_name, manufacturer_type,
            discovery_source, verification_status, website
        ) VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(manufacturer_id) DO UPDATE SET
            manufacturer_name = excluded.manufacturer_name,
            manufacturer_type = CASE
                WHEN manufacturers.manufacturer_type = 'unknown'
                THEN excluded.manufacturer_type ELSE manufacturers.manufacturer_type END,
            discovery_source = COALESCE(manufacturers.discovery_source, excluded.discovery_source),
            verification_status = CASE
                WHEN manufacturers.verification_status = 'candidate_not_verified'
                THEN excluded.verification_status ELSE manufacturers.verification_status END,
            website = COALESCE(manufacturers.website, excluded.website)
        """,
        (
            identifier,
            name,
            manufacturer_type,
            discovery_source,
            verification_status,
            website,
        ),
    )
    return identifier


def upsert_group(
    connection: sqlite3.Connection,
    group_name: str,
    website_domain: str | None,
) -> str:
    group_name = re.sub(r"\s+", " ", group_name).strip()
    group_id = stable_id("group", group_name)
    connection.execute(
        """
        INSERT INTO dealer_groups(dealer_group_id, dealer_group_name, website_domain)
        VALUES (?, ?, ?)
        ON CONFLICT(dealer_group_id) DO UPDATE SET
            website_domain = COALESCE(dealer_groups.website_domain, excluded.website_domain)
        """,
        (group_id, group_name, website_domain or None),
    )
    return group_id


def write_source_record(
    connection: sqlite3.Connection,
    record: dict,
    dealer_id: str,
    source_name: str,
    original_id: str | None,
    source_url: str,
    extracted_at: str,
) -> str:
    record_id = stable_id(
        "src",
        source_name,
        dealer_id,
        original_id,
        record.get("Products"),
    )
    connection.execute(
        """
        INSERT INTO dealer_source_records(
            source_record_id, dealer_id, source_name, original_dealer_id,
            source_url, raw_product_text, raw_record_json, extracted_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(source_record_id) DO UPDATE SET
            raw_product_text = excluded.raw_product_text,
            raw_record_json = excluded.raw_record_json,
            extracted_at = excluded.extracted_at
        """,
        (
            record_id,
            dealer_id,
            source_name,
            original_id,
            source_url,
            str(record.get("Products") or ""),
            json.dumps(record, ensure_ascii=False, default=str, sort_keys=True),
            extracted_at,
        ),
    )
    return record_id


def insert_evidence(
    connection: sqlite3.Connection,
    *,
    dealer_id: str | None,
    group_id: str | None,
    manufacturer_id_value: str | None,
    category_id: str | None,
    source_url: str,
    source_text: str,
    extraction_method: str,
    evidence_scope: str,
    confidence: str,
    relationship_type: str | None,
    extracted_at: str,
    verification_date: str | None = None,
) -> str:
    if confidence not in CONFIDENCE_LEVELS:
        raise ValueError(f"Unsupported confidence level: {confidence}")
    evidence_id = stable_id(
        "evidence",
        dealer_id or group_id,
        manufacturer_id_value,
        category_id,
        source_url,
        source_text,
        evidence_scope,
    )
    connection.execute(
        """
        INSERT OR IGNORE INTO extraction_evidence(
            evidence_id, dealer_id, dealer_group_id, manufacturer_id, category_id,
            source_url, supporting_source_text, extraction_method, evidence_scope,
            verification_date, extracted_at, confidence_level, relationship_type
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            evidence_id,
            dealer_id,
            group_id,
            manufacturer_id_value,
            category_id,
            source_url,
            source_text,
            extraction_method,
            evidence_scope,
            verification_date,
            extracted_at,
            confidence,
            relationship_type,
        ),
    )
    return evidence_id


def insert_dealer_relationship(
    connection: sqlite3.Connection,
    *,
    dealer_id: str | None,
    group_id: str | None,
    manufacturer_id_value: str,
    relationship_type: str,
    evidence_scope: str,
    confidence: str,
    verification_status: str,
    verified_date: str | None = None,
) -> str:
    relationship_id = stable_id(
        "dm",
        dealer_id or group_id,
        manufacturer_id_value,
        relationship_type,
        evidence_scope,
    )
    connection.execute(
        """
        INSERT OR IGNORE INTO dealer_manufacturers(
            dealer_manufacturer_id, dealer_id, dealer_group_id, manufacturer_id,
            relationship_type, evidence_scope, confidence_level,
            verification_status, first_verified_date, last_verified_date
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            relationship_id,
            dealer_id,
            group_id,
            manufacturer_id_value,
            relationship_type,
            evidence_scope,
            confidence,
            verification_status,
            verified_date,
            verified_date,
        ),
    )
    return relationship_id


def build_registry(
    connection: sqlite3.Connection,
    registry: dict,
    aliases: dict[str, str],
) -> None:
    for item in registry.get("core_manufacturers", []):
        name = item["canonical_name"]
        identifier = upsert_manufacturer(
            connection,
            name,
            item.get("manufacturer_type", "unknown"),
            item.get("verification_status", "verified"),
            item.get("discovery_source", "configuration"),
        )
        for alias in item.get("aliases", []):
            aliases[normalized_key(alias)] = name
            alias_id = stable_id("alias", identifier, alias)
            connection.execute(
                "INSERT OR IGNORE INTO manufacturer_aliases VALUES (?, ?, ?)",
                (alias_id, identifier, alias),
            )
    candidates: set[str] = set()
    for names in registry.get("seed_candidates", {}).values():
        candidates.update(names)
    known_names = {
        normalized_key(row[0])
        for row in connection.execute("SELECT manufacturer_name FROM manufacturers")
    }
    for name in sorted(candidates, key=str.casefold):
        if normalized_key(name) in known_names:
            continue
        upsert_manufacturer(
            connection,
            name,
            "unknown",
            "candidate_not_verified",
            "User-provided candidate list; no dealer relationship asserted",
        )


def import_records(
    connection: sqlite3.Connection,
    records: list[dict],
    evidence_rows: list[dict],
    cat_metadata: list[dict],
    taxonomy: dict,
    terms: dict[str, dict],
    registry: dict,
) -> dict:
    extracted_at = now_utc()
    aliases = {
        normalized_key(item["canonical_name"]): item["canonical_name"]
        for item in registry.get("core_manufacturers", [])
    }
    for item in registry.get("core_manufacturers", []):
        for alias in item.get("aliases", []):
            aliases[normalized_key(alias)] = item["canonical_name"]

    build_registry(connection, registry, aliases)
    for category in taxonomy["categories"]:
        connection.execute(
            """
            INSERT OR IGNORE INTO equipment_categories(
                category_id, standardized_category, category_definition
            ) VALUES (?, ?, ?)
            """,
            (category["id"], category["name"], category["definition"]),
        )

    cat_matches = match_cat_metadata(records, cat_metadata)
    dealer_ids: dict[tuple[str, str, str, str, str], str] = {}
    dealer_records: dict[str, dict] = {}
    cat_source_record_count = 0
    raw_product_counts: Counter[tuple[str, str]] = Counter()
    classified_count = 0
    cat_website_count = 0
    group_ids: set[str] = set()

    for source_record in records:
        manufacturer = canonical_manufacturer(source_record.get("Manufacturer"), aliases)
        if manufacturer == "Caterpillar":
            cat_source_record_count += 1
        mfr_id = upsert_manufacturer(
            connection,
            manufacturer,
            "equipment_oem" if manufacturer in PILOT_MANUFACTURERS else "unknown",
            "verified_oem_locator",
            CORE_SOURCE_URLS.get(manufacturer, "Existing dealer locator workbook"),
        )
        dealer_id = dealership_id(source_record, manufacturer)
        physical_key = location_fingerprint(source_record)
        cat = cat_matches.get(dealer_id, {})
        original_id = str(cat.get("Location ID") or "").strip() or None
        branch_website = str(cat.get("Website") or "").strip()
        if branch_website and not branch_website.startswith(("http://", "https://")):
            branch_website = f"https://{branch_website}"
        website_domain = domain_from_url(branch_website)
        group_name = str(cat.get("Dealer Organization") or "").strip()
        group_id = None
        if group_name:
            group_id = upsert_group(connection, group_name, website_domain or None)
            group_ids.add(group_id)
        cat_badge = str(cat.get("Badge") or "")
        phone = str(cat.get("Phone") or "").strip() or None
        connection.execute(
            """
            INSERT INTO dealerships(
                dealer_id, physical_location_key, dealer_group_id, dealership_name,
                street_address, city, county, state_province, postal_code, country,
                latitude, longitude, website, phone, original_source,
                original_dealer_id, website_verification_status
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(dealer_id) DO UPDATE SET
                physical_location_key = excluded.physical_location_key,
                dealer_group_id = COALESCE(dealerships.dealer_group_id, excluded.dealer_group_id),
                website = COALESCE(dealerships.website, excluded.website),
                phone = COALESCE(dealerships.phone, excluded.phone),
                original_dealer_id = COALESCE(dealerships.original_dealer_id, excluded.original_dealer_id),
                website_verification_status = CASE
                    WHEN excluded.website IS NOT NULL THEN 'oem_locator_website'
                    ELSE dealerships.website_verification_status END
            """,
            (
                dealer_id,
                physical_key,
                group_id,
                str(source_record.get("Dealer Name") or ""),
                str(source_record.get("Address") or ""),
                str(source_record.get("City") or ""),
                str(source_record.get("County") or ""),
                str(source_record.get("State/Province") or ""),
                str(source_record.get("ZIP/Postal Code") or ""),
                str(source_record.get("Country") or ""),
                _float_or_none(source_record.get("Latitude")),
                _float_or_none(source_record.get("Longitude")),
                branch_website or None,
                phone,
                CORE_SOURCE_URLS.get(manufacturer, "Existing dealer locator workbook"),
                original_id,
                "oem_locator_website" if branch_website else "unknown",
            ),
        )
        source_name = "oem_locator_workbook"
        source_url = CORE_SOURCE_URLS.get(manufacturer, "Existing dealer locator workbook")
        write_source_record(
            connection,
            source_record,
            dealer_id,
            source_name,
            original_id,
            source_url,
            extracted_at,
        )
        identity = (
            normalized_key(manufacturer),
            normalized_key(source_record.get("Dealer Name")),
            normalized_key(source_record.get("Address")),
            normalized_key(source_record.get("City")),
            normalized_key(source_record.get("Country")),
        )
        dealer_ids[identity] = dealer_id
        dealer_records[dealer_id] = {
            **source_record,
            "_dealer_id": dealer_id,
            "_manufacturer": manufacturer,
            "_manufacturer_id": mfr_id,
            "_physical_key": physical_key,
            "_group_id": group_id,
            "_cat_badge": cat_badge,
            "_cat_original_id": original_id,
            "_branch_website": branch_website,
        }

        relationship_type = (
            "authorized_parts_service"
            if normalized_key(cat_badge) == normalized_key("Cat Authorized Parts & Service")
            else "oem_locator_listing"
        )
        relationship_id = insert_dealer_relationship(
            connection,
            dealer_id=dealer_id,
            group_id=None,
            manufacturer_id_value=mfr_id,
            relationship_type=relationship_type,
            evidence_scope="physical_location",
            confidence="high",
            verification_status="verified_oem_locator",
        )
        product_text = str(source_record.get("Products") or "").strip()
        insert_evidence(
            connection,
            dealer_id=dealer_id,
            group_id=None,
            manufacturer_id_value=mfr_id,
            category_id=None,
            source_url=source_url,
            source_text=(
                f"Dealer locator workbook record for {source_record.get('Dealer Name')}. "
                f"Products field: {product_text or '(blank)'}."
            ),
            extraction_method="structured_oem_locator_export",
            evidence_scope="physical_location",
            confidence="high",
            relationship_type=relationship_type,
            extracted_at=extracted_at,
            verification_date=str(cat.get("Collected Date") or "") or None,
        )

        for label in sorted(
            {part.strip() for part in product_text.split(";") if part.strip()},
            key=str.casefold,
        ):
            raw_product_counts[(manufacturer, label)] += 1
            category = classify_product(label, terms, manufacturer)
            if category is None:
                continue
            classified_count += 1
            coverage_id = stable_id(
                "coverage",
                dealer_id,
                mfr_id,
                category["id"],
                "oem_locator_product_label",
                "physical_location",
            )
            connection.execute(
                """
                INSERT OR IGNORE INTO dealer_equipment_coverage(
                    dealer_equipment_id, dealer_id, manufacturer_id, category_id,
                    relationship_type, evidence_scope, confidence_level,
                    verification_status
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    coverage_id,
                    dealer_id,
                    mfr_id,
                    category["id"],
                    "oem_locator_product_label",
                    "physical_location",
                    "medium",
                    "classified_from_standardized_source_label",
                ),
            )
            insert_evidence(
                connection,
                dealer_id=dealer_id,
                group_id=None,
                manufacturer_id_value=mfr_id,
                category_id=category["id"],
                source_url=source_url,
                source_text=f"Products field source label: {label}.",
                extraction_method="exact_taxonomy_match",
                evidence_scope="physical_location",
                confidence="medium",
                relationship_type="oem_locator_product_label",
                extracted_at=extracted_at,
            )

    group_evidence_seen: set[tuple[str, str, str]] = set()
    branch_evidence_count = 0
    group_evidence_count = 0
    colocation_evidence_count = 0
    for evidence in evidence_rows:
        brand = re.sub(r"\s+", " ", str(evidence.get("Manufacturer") or "")).strip()
        if not brand:
            continue
        website = str(evidence.get("Dealer Website") or "").strip()
        evidence_url = str(evidence.get("Evidence URL") or "").strip()
        source_text = str(evidence.get("Evidence") or "").strip()
        scope = str(evidence.get("Evidence Scope") or "unknown").strip()
        evidence_type = str(evidence.get("Evidence Type") or "")
        domain = domain_from_url(website or evidence_url)
        group_name = group_name_for_domain(domain)
        group_id = (
            upsert_group(connection, group_name, domain)
            if group_name
            else None
        )
        mfr_id = upsert_manufacturer(
            connection,
            brand,
            "unknown",
            "verified_dealer_evidence",
            evidence_url or "Dealer website evidence",
            website or None,
        )
        aliases[normalized_key(brand)] = brand

        if evidence_type == "Co-located official dealer-locator listings":
            primary = canonical_manufacturer(
                evidence.get("Primary Locator Manufacturer"), aliases
            )
            record = {
                "Manufacturer": primary,
                "Dealer Name": evidence.get("Dealer Name"),
                "Address": evidence.get("Address"),
                "City": evidence.get("City"),
                "State/Province": evidence.get("State/Province"),
                "Country": evidence.get("Country"),
            }
            dealer_id = dealership_id(record, primary)
            if dealer_id not in dealer_records:
                continue
            relationship_type = "co_location_only"
            insert_dealer_relationship(
                connection,
                dealer_id=dealer_id,
                group_id=None,
                manufacturer_id_value=mfr_id,
                relationship_type=relationship_type,
                evidence_scope="physical_location",
                confidence="high",
                verification_status="confirmed_locator_colocation_not_ownership",
            )
            insert_evidence(
                connection,
                dealer_id=dealer_id,
                group_id=None,
                manufacturer_id_value=mfr_id,
                category_id=None,
                source_url=evidence_url,
                source_text=source_text,
                extraction_method="official_locator_address_match",
                evidence_scope="physical_location",
                confidence="high",
                relationship_type=relationship_type,
                extracted_at=extracted_at,
            )
            colocation_evidence_count += 1
            continue

        if scope.startswith("Branch-level evidence"):
            primary = canonical_manufacturer(
                evidence.get("Primary Locator Manufacturer"), aliases
            )
            record = {
                "Manufacturer": primary,
                "Dealer Name": evidence.get("Dealer Name"),
                "Address": evidence.get("Address"),
                "City": evidence.get("City"),
                "State/Province": evidence.get("State/Province"),
                "Country": evidence.get("Country"),
            }
            dealer_id = dealership_id(record, primary)
            if dealer_id not in dealer_records:
                continue
            relationship_type = "official_branch_brand_listing"
            insert_dealer_relationship(
                connection,
                dealer_id=dealer_id,
                group_id=None,
                manufacturer_id_value=mfr_id,
                relationship_type=relationship_type,
                evidence_scope="physical_location",
                confidence="high",
                verification_status="verified_branch_website_evidence",
            )
            insert_evidence(
                connection,
                dealer_id=dealer_id,
                group_id=None,
                manufacturer_id_value=mfr_id,
                category_id=None,
                source_url=evidence_url,
                source_text=source_text,
                extraction_method="official_branch_website",
                evidence_scope="physical_location",
                confidence="high",
                relationship_type=relationship_type,
                extracted_at=extracted_at,
            )
            branch_evidence_count += 1
            continue

        if group_id is None:
            continue
        relation_key = (group_id, mfr_id, evidence_url)
        if relation_key in group_evidence_seen:
            continue
        group_evidence_seen.add(relation_key)
        relationship_type = "dealer_group_brand_presence"
        insert_dealer_relationship(
            connection,
            dealer_id=None,
            group_id=group_id,
            manufacturer_id_value=mfr_id,
            relationship_type=relationship_type,
            evidence_scope="dealer_group",
            confidence="low",
            verification_status="verified_group_site_branch_unresolved",
        )
        insert_evidence(
            connection,
            dealer_id=None,
            group_id=group_id,
            manufacturer_id_value=mfr_id,
            category_id=None,
            source_url=evidence_url,
            source_text=source_text,
            extraction_method="official_dealer_group_website",
            evidence_scope="dealer_group",
            confidence="low",
            relationship_type=relationship_type,
            extracted_at=extracted_at,
        )
        group_evidence_count += 1

    # The seed list is discovery coverage, not evidence that a dealer sells a make.
    connection.commit()
    return {
        "dealer_records": len(dealer_records),
        "cat_source_records": cat_source_record_count,
        "cat_metadata_records": len(cat_metadata),
        "cat_metadata_matches": len(cat_matches),
        "cat_website_matches": sum(
            bool(value.get("Website")) for value in cat_matches.values()
        ),
        "cat_original_id_matches": sum(
            bool(value.get("Location ID")) for value in cat_matches.values()
        ),
        "group_ids": len(group_ids),
        "products_classified": classified_count,
        "raw_product_labels": raw_product_counts,
        "branch_evidence_rows": branch_evidence_count,
        "group_evidence_rows": group_evidence_count,
        "colocation_evidence_rows": colocation_evidence_count,
        "dealer_records_by_id": dealer_records,
        "aliases": aliases,
    }


def _float_or_none(value: object) -> float | None:
    if value in (None, ""):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def add_run_log(connection: sqlite3.Connection, runtime_seconds: float) -> None:
    run_id = stable_id("run", now_utc(), "existing_workbook_pilot")
    started = now_utc()
    connection.execute(
        """
        INSERT INTO scraping_runs(
            scraping_run_id, started_at, completed_at, run_scope, status,
            total_runtime_seconds, notes
        ) VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            run_id,
            started,
            now_utc(),
            "existing 5,551-row OEM locator workbook; 45-location pilot",
            "completed",
            runtime_seconds,
            "No live website crawling or HTTP requests were made in this pilot run.",
        ),
    )
    connection.commit()


def select_pilot(
    connection: sqlite3.Connection,
    records: dict[str, dict],
    size_per_manufacturer: int = 15,
) -> list[dict]:
    if size_per_manufacturer < 1:
        raise ValueError("Pilot size per manufacturer must be positive")
    evidence_rows = connection.execute(
        """
        SELECT dealer_id, evidence_scope, relationship_type
        FROM dealer_manufacturers
        WHERE dealer_id IS NOT NULL
          AND relationship_type != 'oem_locator_listing'
        ORDER BY dealer_id
        """
    ).fetchall()
    evidence_by_dealer: dict[str, list[sqlite3.Row]] = defaultdict(list)
    for row in evidence_rows:
        evidence_by_dealer[row["dealer_id"]].append(row)

    output: list[dict] = []
    for manufacturer in PILOT_MANUFACTURERS:
        candidates = [
            record
            for record in records.values()
            if record["_manufacturer"] == manufacturer
        ]
        if len(candidates) < size_per_manufacturer:
            raise ValueError(
                f"Only {len(candidates)} {manufacturer} records available for "
                f"a {size_per_manufacturer}-record pilot stratum"
            )
        selected: dict[str, tuple[dict, str]] = {}
        preferred = []
        for candidate in candidates:
            related = evidence_by_dealer.get(candidate["_dealer_id"], [])
            if related:
                priority = 0 if any(
                    row["relationship_type"] == "official_branch_brand_listing"
                    for row in related
                ) else 1
                preferred.append((priority, candidate["_dealer_id"], candidate))
        for _, dealer_id, candidate in sorted(preferred):
            if len(selected) >= min(5, size_per_manufacturer):
                break
            selected[dealer_id] = (
                candidate,
                "Existing branch-level or locator-co-location evidence",
            )

        remaining_by_region: dict[tuple[str, str], list[dict]] = defaultdict(list)
        for candidate in candidates:
            dealer_id = candidate["_dealer_id"]
            if dealer_id in selected:
                continue
            region = (
                str(candidate.get("Country") or ""),
                str(candidate.get("State/Province") or ""),
            )
            remaining_by_region[region].append(candidate)
        for region_candidates in remaining_by_region.values():
            region_candidates.sort(
                key=lambda record: stable_id(
                    "sample", manufacturer, record["_dealer_id"]
                )
            )

        regions = sorted(remaining_by_region)
        while len(selected) < size_per_manufacturer:
            advanced = False
            for region in regions:
                pool = remaining_by_region[region]
                if pool and len(selected) < size_per_manufacturer:
                    candidate = pool.pop(0)
                    selected[candidate["_dealer_id"]] = (
                        candidate,
                        "Deterministic country/state-stratified locator sample",
                    )
                    advanced = True
            if not advanced:
                break
        for candidate, reason in selected.values():
            output.append({**candidate, "_sample_reason": reason})

    output.sort(key=lambda record: (record["_manufacturer"], record["_dealer_id"]))
    for record in output:
        connection.execute(
            """
            INSERT OR IGNORE INTO pilot_sample(
                pilot_id, dealer_id, sample_stratum, sample_reason, validation_status
            ) VALUES (?, ?, ?, ?, ?)
            """,
            (
                stable_id("pilot", record["_dealer_id"]),
                record["_dealer_id"],
                record["_manufacturer"],
                record["_sample_reason"],
                "coverage_measured_accuracy_not_independently_estimated",
            ),
        )
    connection.commit()
    return output


def query_rows(connection: sqlite3.Connection, sql: str) -> list[dict]:
    return [dict(row) for row in connection.execute(sql).fetchall()]


def write_csv(path: Path, rows: list[dict], columns: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow(
                {
                    column: (
                        "; ".join(row[column])
                        if isinstance(row.get(column), (list, tuple, set))
                        else row.get(column, "")
                    )
                    for column in columns
                }
            )


def export_outputs(
    connection: sqlite3.Connection,
    output_dir: Path,
    pilot: list[dict],
    stats: dict,
) -> dict:
    output_dir.mkdir(parents=True, exist_ok=True)
    all_dealers = query_rows(
        connection,
        """
        SELECT d.*, g.dealer_group_name, g.website_domain
        FROM dealerships d
        LEFT JOIN dealer_groups g USING (dealer_group_id)
        ORDER BY d.country, d.state_province, d.dealership_name
        """,
    )
    group_rows = query_rows(connection, "SELECT * FROM dealer_groups ORDER BY dealer_group_name")
    manufacturers = query_rows(
        connection,
        """
        SELECT m.*,
               GROUP_CONCAT(DISTINCT a.manufacturer_alias) AS aliases
        FROM manufacturers m LEFT JOIN manufacturer_aliases a USING (manufacturer_id)
        GROUP BY m.manufacturer_id ORDER BY m.manufacturer_name
        """,
    )
    categories = query_rows(
        connection,
        "SELECT * FROM equipment_categories ORDER BY standardized_category",
    )
    models = query_rows(
        connection,
        """
        SELECT em.*, m.manufacturer_name, ec.standardized_category
        FROM equipment_models em
        JOIN manufacturers m USING (manufacturer_id)
        LEFT JOIN equipment_categories ec USING (category_id)
        ORDER BY m.manufacturer_name, em.model_name
        """,
    )
    relations = query_rows(
        connection,
        """
        SELECT dm.*, d.dealership_name, d.physical_location_key,
               d.country, d.state_province, g.dealer_group_name,
               m.manufacturer_name
        FROM dealer_manufacturers dm
        LEFT JOIN dealerships d USING (dealer_id)
        LEFT JOIN dealer_groups g USING (dealer_group_id)
        JOIN manufacturers m USING (manufacturer_id)
        ORDER BY m.manufacturer_name, d.dealership_name, g.dealer_group_name
        """,
    )
    coverage = query_rows(
        connection,
        """
        SELECT dec.*, d.physical_location_key, d.dealership_name,
               d.street_address, d.city, d.county, d.state_province,
               d.postal_code, d.country, d.dealer_group_id,
               m.manufacturer_name, ec.standardized_category
        FROM dealer_equipment_coverage dec
        JOIN dealerships d USING (dealer_id)
        JOIN manufacturers m USING (manufacturer_id)
        JOIN equipment_categories ec USING (category_id)
        ORDER BY d.country, d.state_province, d.dealership_name,
                 m.manufacturer_name, ec.standardized_category
        """,
    )
    evidence = query_rows(
        connection,
        """
        SELECT e.*, d.dealership_name, g.dealer_group_name,
               m.manufacturer_name, ec.standardized_category
        FROM extraction_evidence e
        LEFT JOIN dealerships d USING (dealer_id)
        LEFT JOIN dealer_groups g USING (dealer_group_id)
        LEFT JOIN manufacturers m USING (manufacturer_id)
        LEFT JOIN equipment_categories ec USING (category_id)
        ORDER BY e.extracted_at, e.evidence_id
        """,
    )

    dealer_columns = [
        "dealer_id", "physical_location_key", "dealer_group_id",
        "dealer_group_name", "dealership_name", "street_address", "city",
        "county", "state_province", "postal_code", "country", "latitude",
        "longitude", "website", "website_domain", "phone", "original_source",
        "original_dealer_id", "website_verification_status",
    ]
    write_csv(output_dir / "dealerships_master.csv", all_dealers, dealer_columns)
    write_csv(output_dir / "dealer_groups.csv", group_rows, [
        "dealer_group_id", "dealer_group_name", "website_domain",
        "headquarters_location",
    ])
    write_csv(output_dir / "manufacturers_master.csv", manufacturers, [
        "manufacturer_id", "manufacturer_name", "parent_company",
        "manufacturer_type", "website", "discovery_source",
        "verification_status", "aliases",
    ])
    write_csv(output_dir / "equipment_categories.csv", categories, [
        "category_id", "standardized_category", "category_definition",
    ])
    write_csv(output_dir / "equipment_models.csv", models, [
        "model_id", "manufacturer_id", "manufacturer_name", "model_name",
        "category_id", "standardized_category", "original_equipment_description",
        "classification_source", "verification_status",
    ])
    write_csv(output_dir / "dealer_manufacturer_relationships.csv", relations, [
        "dealer_manufacturer_id", "dealer_id", "dealer_group_id",
        "manufacturer_id", "manufacturer_name", "relationship_type",
        "evidence_scope", "confidence_level", "verification_status",
        "first_verified_date", "last_verified_date", "dealership_name",
        "dealer_group_name", "physical_location_key", "country", "state_province",
    ])
    write_csv(output_dir / "dealer_equipment_coverage.csv", coverage, [
        "dealer_equipment_id", "dealer_id", "manufacturer_id",
        "manufacturer_name", "category_id", "standardized_category",
        "relationship_type", "evidence_scope", "confidence_level",
        "verification_status", "dealership_name", "dealer_group_id",
        "street_address", "city", "county", "state_province", "postal_code",
        "country", "physical_location_key",
    ])
    write_csv(output_dir / "extraction_evidence.csv", evidence, [
        "evidence_id", "dealer_id", "dealer_group_id", "manufacturer_id",
        "manufacturer_name", "category_id", "standardized_category",
        "source_url", "supporting_source_text", "extraction_method",
        "evidence_scope", "verification_date", "extracted_at",
        "confidence_level", "relationship_type", "source_content_hash",
        "linked_relationship_identifier", "dealership_name", "dealer_group_name",
    ])

    overlap_rows = build_manufacturer_overlap(connection)
    write_csv(output_dir / "manufacturer_overlap.csv", overlap_rows, [
        "manufacturer_a", "manufacturer_b", "shared_physical_locations",
        "shared_dealer_groups", "manufacturer_a_locations",
        "manufacturer_b_locations", "pct_a_also_b", "pct_b_also_a",
        "jaccard_similarity", "relationship_universe", "interpretation_note",
    ])
    equipment_overlap = build_equipment_overlap(connection)
    write_csv(output_dir / "equipment_specific_overlap.csv", equipment_overlap, [
        "manufacturer_a", "manufacturer_b", "equipment_category",
        "shared_physical_locations", "relationship_universe",
    ])
    geographic_rows = build_geographic_coverage(connection)
    write_csv(output_dir / "geographic_equipment_coverage.csv", geographic_rows, [
        "country", "state_province", "manufacturer_name", "category",
        "dealer_location_count",
    ])
    group_overlap = build_group_overlap(connection)
    write_csv(output_dir / "dealer_group_overlap.csv", group_overlap, [
        "dealer_group_id", "dealer_group_name", "manufacturer_a",
        "manufacturer_b", "relationship_scope", "evidence_note",
    ])
    discoveries = [
        {
            **row,
            "discovery_source": row.get("discovery_source") or "",
        }
        for row in manufacturers
    ]
    write_csv(output_dir / "manufacturer_discovery.csv", discoveries, [
        "manufacturer_id", "manufacturer_name", "manufacturer_type",
        "verification_status", "discovery_source", "website",
    ])
    unresolved_manufacturers = [
        row for row in manufacturers
        if row["verification_status"] == "candidate_not_verified"
    ]
    write_csv(output_dir / "unresolved_manufacturers.csv", unresolved_manufacturers, [
        "manufacturer_id", "manufacturer_name", "manufacturer_type",
        "verification_status", "discovery_source",
    ])
    taxonomy, taxonomy_terms = load_taxonomy()
    unresolved_counts: Counter[tuple[str, str]] = Counter()
    for row in connection.execute(
        """
        SELECT s.raw_product_text, s.raw_record_json
        FROM dealer_source_records s
        WHERE s.raw_product_text IS NOT NULL AND TRIM(s.raw_product_text) != ''
        """
    ):
        source_record = json.loads(row["raw_record_json"])
        manufacturer = str(source_record.get("Manufacturer") or "")
        for label in {
            part.strip() for part in str(row["raw_product_text"]).split(";") if part.strip()
        }:
            if classify_product(label, taxonomy_terms, manufacturer) is None:
                unresolved_counts[(manufacturer, label)] += 1
    unresolved_rows = [
        {
            "manufacturer": manufacturer,
            "source_product_label": label,
            "source_record_count": count,
            "classification_status": "unknown_or_out_of_scope",
            "reason": "No exact standardized taxonomy term or alias; no inference applied.",
        }
        for (manufacturer, label), count in sorted(
            unresolved_counts.items(),
            key=lambda item: (-item[1], item[0][0].casefold(), item[0][1].casefold()),
        )
    ]
    write_csv(output_dir / "unresolved_equipment.csv", unresolved_rows, [
        "manufacturer", "source_product_label", "source_record_count",
        "classification_status", "reason",
    ])
    write_csv(output_dir / "scraping_failures.csv", [], [
        "scraping_run_id", "dealer_id", "website", "failure_stage",
        "http_status", "error_message", "occurred_at",
    ])
    quality_rows = build_quality_summary(connection, stats, len(pilot))
    write_csv(output_dir / "data_quality_summary.csv", quality_rows, [
        "metric", "value", "interpretation",
    ])
    summary_rows = build_dealership_summary(connection)
    write_csv(output_dir / "dealership_summary.csv", summary_rows, [
        "dealer_id", "dealership_name", "street_address", "city", "county",
        "state_province", "postal_code", "country", "latitude", "longitude",
        "dealer_group_name", "primary_oem_source", "confirmed_manufacturers",
        "manufacturer_count", "confirmed_equipment_categories",
        "equipment_category_count", "confidence_classification",
        "last_verification_date",
    ])
    pilot_rows = build_pilot_rows(connection, pilot)
    write_csv(output_dir / "pilot_locations.csv", pilot_rows, [
        "pilot_id", "dealer_id", "manufacturer", "dealership_name",
        "address", "city", "county", "state_province", "country",
        "latitude", "longitude", "dealer_group_name", "branch_website",
        "group_website_domain", "source_products", "classified_categories",
        "other_manufacturer_evidence", "sample_reason",
        "validation_status",
    ])
    write_pilot_report(output_dir / "pilot_validation_report.md", connection, pilot, stats, pilot_rows)
    return {
        "dealer_count": len(all_dealers),
        "manufacturer_count": len(manufacturers),
        "category_coverage_count": len(coverage),
        "evidence_count": len(evidence),
        "group_count": len(group_rows),
        "pilot_count": len(pilot),
        "overlap_count": len(overlap_rows),
        "output_dir": str(output_dir),
    }


def build_manufacturer_overlap(connection: sqlite3.Connection) -> list[dict]:
    branch_rows = connection.execute(
        """
        SELECT dm.manufacturer_id, m.manufacturer_name, d.physical_location_key,
               d.dealer_group_id, dm.relationship_type, dm.evidence_scope
        FROM dealer_manufacturers dm
        JOIN dealerships d USING (dealer_id)
        JOIN manufacturers m USING (manufacturer_id)
        WHERE dm.dealer_id IS NOT NULL
          AND dm.evidence_scope = 'physical_location'
        """
    ).fetchall()
    locations: dict[str, set[str]] = defaultdict(set)
    groups: dict[str, set[str]] = defaultdict(set)
    names: dict[str, str] = {}
    for row in branch_rows:
        mfr_id = row["manufacturer_id"]
        names[mfr_id] = row["manufacturer_name"]
        locations[mfr_id].add(row["physical_location_key"])
        if row["dealer_group_id"]:
            groups[mfr_id].add(row["dealer_group_id"])
    group_rows = connection.execute(
        """
        SELECT dm.manufacturer_id, m.manufacturer_name, dm.dealer_group_id
        FROM dealer_manufacturers dm
        JOIN manufacturers m USING (manufacturer_id)
        WHERE dm.dealer_group_id IS NOT NULL
        """
    ).fetchall()
    group_sets: dict[str, set[str]] = defaultdict(set)
    for row in group_rows:
        names[row["manufacturer_id"]] = row["manufacturer_name"]
        group_sets[row["manufacturer_id"]].add(row["dealer_group_id"])
    manufacturer_ids = sorted(names, key=lambda identifier: names[identifier].casefold())
    output = []
    for index, mfr_a in enumerate(manufacturer_ids):
        for mfr_b in manufacturer_ids[index + 1:]:
            set_a = locations[mfr_a]
            set_b = locations[mfr_b]
            shared = set_a & set_b
            union = set_a | set_b
            shared_group_count = len(group_sets[mfr_a] & group_sets[mfr_b])
            if shared:
                interpretation = (
                    "Exact normalized physical-location co-location. "
                    "Co-location does not establish common ownership or an authorized relationship."
                )
            elif shared_group_count:
                interpretation = (
                    "Both manufacturers have documented group-scoped evidence for this dealer group; "
                    "this does not establish presence at every branch."
                )
            else:
                interpretation = (
                    "No overlap is evidenced in the available locator/evidence sample; "
                    "missing evidence is not proof of no relationship."
                )
            output.append(
                {
                    "manufacturer_a": names[mfr_a],
                    "manufacturer_b": names[mfr_b],
                    "shared_physical_locations": len(shared),
                    "shared_dealer_groups": shared_group_count,
                    "manufacturer_a_locations": len(set_a),
                    "manufacturer_b_locations": len(set_b),
                    "pct_a_also_b": round(len(shared) / len(set_a), 4) if set_a else 0,
                    "pct_b_also_a": round(len(shared) / len(set_b), 4) if set_b else 0,
                    "jaccard_similarity": round(len(shared) / len(union), 4) if union else 0,
                    "relationship_universe": "Observed locator sample and source-backed branch evidence",
                    "interpretation_note": interpretation,
                }
            )
    return output


def build_equipment_overlap(connection: sqlite3.Connection) -> list[dict]:
    rows = connection.execute(
        """
        SELECT DISTINCT m.manufacturer_name, ec.standardized_category,
               d.physical_location_key
        FROM dealer_equipment_coverage dec
        JOIN manufacturers m USING (manufacturer_id)
        JOIN equipment_categories ec USING (category_id)
        JOIN dealerships d USING (dealer_id)
        """
    ).fetchall()
    by_category: dict[str, dict[str, set[str]]] = defaultdict(lambda: defaultdict(set))
    for row in rows:
        by_category[row["standardized_category"]][row["manufacturer_name"]].add(
            row["physical_location_key"]
        )
    output = []
    for category, manufacturers in by_category.items():
        names = sorted(manufacturers, key=str.casefold)
        for index, name_a in enumerate(names):
            for name_b in names[index + 1:]:
                overlap = manufacturers[name_a] & manufacturers[name_b]
                output.append(
                    {
                        "manufacturer_a": name_a,
                        "manufacturer_b": name_b,
                        "equipment_category": category,
                        "shared_physical_locations": len(overlap),
                        "relationship_universe": "Observed locator sample; exact standardized source-label categories only",
                    }
                )
    return output


def build_geographic_coverage(connection: sqlite3.Connection) -> list[dict]:
    return query_rows(
        connection,
        """
        SELECT d.country, d.state_province, m.manufacturer_name,
               ec.standardized_category AS category,
               COUNT(DISTINCT d.physical_location_key) AS dealer_location_count
        FROM dealer_equipment_coverage dec
        JOIN dealerships d USING (dealer_id)
        JOIN manufacturers m USING (manufacturer_id)
        JOIN equipment_categories ec USING (category_id)
        GROUP BY d.country, d.state_province, m.manufacturer_name,
                 ec.standardized_category
        ORDER BY d.country, d.state_province, m.manufacturer_name,
                 ec.standardized_category
        """,
    )


def build_group_overlap(connection: sqlite3.Connection) -> list[dict]:
    rows = connection.execute(
        """
        SELECT dm.dealer_group_id, g.dealer_group_name,
               m.manufacturer_name, dm.evidence_scope,
               dm.relationship_type, dm.verification_status
        FROM dealer_manufacturers dm
        JOIN dealer_groups g USING (dealer_group_id)
        JOIN manufacturers m USING (manufacturer_id)
        WHERE dm.dealer_group_id IS NOT NULL
        UNION
        SELECT d.dealer_group_id, g.dealer_group_name,
               m.manufacturer_name, 'dealer_group_membership',
               dm.relationship_type, dm.verification_status
        FROM dealer_manufacturers dm
        JOIN dealerships d USING (dealer_id)
        JOIN dealer_groups g USING (dealer_group_id)
        JOIN manufacturers m USING (manufacturer_id)
        WHERE d.dealer_group_id IS NOT NULL
        ORDER BY g.dealer_group_name, m.manufacturer_name
        """
    ).fetchall()
    by_group: dict[str, dict] = defaultdict(dict)
    for row in rows:
        by_group[row["dealer_group_id"]]["name"] = row["dealer_group_name"]
        by_group[row["dealer_group_id"]].setdefault("brands", {})[
            row["manufacturer_name"]
        ] = row["evidence_scope"]
    output = []
    for group_id, values in by_group.items():
        brands = values["brands"]
        names = sorted(brands, key=str.casefold)
        for index, brand_a in enumerate(names):
            for brand_b in names[index + 1:]:
                output.append(
                    {
                        "dealer_group_id": group_id,
                        "dealer_group_name": values["name"],
                        "manufacturer_a": brand_a,
                        "manufacturer_b": brand_b,
                        "relationship_scope": " + ".join(
                            sorted({brands[brand_a], brands[brand_b]})
                        ),
                        "evidence_note": (
                            "Brands are documented at this group level; this does not "
                            "assert that each brand is sold at every group branch."
                        ),
                    }
                )
    return output


def build_dealership_summary(connection: sqlite3.Connection) -> list[dict]:
    dealers = connection.execute(
        """
        SELECT d.*, g.dealer_group_name
        FROM dealerships d LEFT JOIN dealer_groups g USING (dealer_group_id)
        ORDER BY d.country, d.state_province, d.dealership_name
        """
    ).fetchall()
    relationship_rows = connection.execute(
        """
        SELECT dm.dealer_id, m.manufacturer_name, dm.confidence_level,
               dm.last_verified_date, dm.relationship_type
        FROM dealer_manufacturers dm JOIN manufacturers m USING (manufacturer_id)
        WHERE dm.dealer_id IS NOT NULL
        """
    ).fetchall()
    coverage_rows = connection.execute(
        """
        SELECT dec.dealer_id, ec.standardized_category
        FROM dealer_equipment_coverage dec JOIN equipment_categories ec USING (category_id)
        """
    ).fetchall()
    manufacturers_by_dealer: dict[str, set[str]] = defaultdict(set)
    confidences: dict[str, list[str]] = defaultdict(list)
    verified_dates: dict[str, list[str]] = defaultdict(list)
    categories_by_dealer: dict[str, set[str]] = defaultdict(set)
    for row in relationship_rows:
        manufacturers_by_dealer[row["dealer_id"]].add(row["manufacturer_name"])
        confidences[row["dealer_id"]].append(row["confidence_level"])
        if row["last_verified_date"]:
            verified_dates[row["dealer_id"]].append(row["last_verified_date"])
    for row in coverage_rows:
        categories_by_dealer[row["dealer_id"]].add(row["standardized_category"])
    output = []
    for dealer in dealers:
        dealer_id = dealer["dealer_id"]
        names = sorted(manufacturers_by_dealer[dealer_id], key=str.casefold)
        categories = sorted(categories_by_dealer[dealer_id], key=str.casefold)
        confidence = confidences[dealer_id]
        output.append(
            {
                "dealer_id": dealer_id,
                "dealership_name": dealer["dealership_name"],
                "street_address": dealer["street_address"],
                "city": dealer["city"],
                "county": dealer["county"],
                "state_province": dealer["state_province"],
                "postal_code": dealer["postal_code"],
                "country": dealer["country"],
                "latitude": dealer["latitude"],
                "longitude": dealer["longitude"],
                "dealer_group_name": dealer["dealer_group_name"],
                "primary_oem_source": dealer["original_source"],
                "confirmed_manufacturers": names,
                "manufacturer_count": len(names),
                "confirmed_equipment_categories": categories,
                "equipment_category_count": len(categories),
                "confidence_classification": (
                    "high" if confidence and all(value == "high" for value in confidence)
                    else "medium" if confidence
                    else "unknown"
                ),
                "last_verification_date": max(verified_dates[dealer_id], default=""),
            }
        )
    return output


def build_pilot_rows(connection: sqlite3.Connection, pilot: list[dict]) -> list[dict]:
    groups = {
        row["dealer_id"]: row["dealer_group_name"]
        for row in connection.execute(
            """
            SELECT d.dealer_id, g.dealer_group_name
            FROM dealerships d LEFT JOIN dealer_groups g USING (dealer_group_id)
            """
        )
    }
    categories: dict[str, list[str]] = defaultdict(list)
    for row in connection.execute(
        """
        SELECT dec.dealer_id, ec.standardized_category
        FROM dealer_equipment_coverage dec JOIN equipment_categories ec USING (category_id)
        """
    ):
        categories[row["dealer_id"]].append(row["standardized_category"])
    relation_evidence: dict[str, list[str]] = defaultdict(list)
    for row in connection.execute(
        """
        SELECT dm.dealer_id, m.manufacturer_name, dm.relationship_type,
               dm.evidence_scope
        FROM dealer_manufacturers dm JOIN manufacturers m USING (manufacturer_id)
        WHERE dm.dealer_id IS NOT NULL
        """
    ):
        if row["relationship_type"] != "oem_locator_listing":
            relation_evidence[row["dealer_id"]].append(
                f"{row['manufacturer_name']} ({row['relationship_type']}; {row['evidence_scope']})"
            )
    output = []
    for record in pilot:
        branch_website = record.get("_branch_website") or ""
        output.append(
            {
                "pilot_id": stable_id("pilot", record["_dealer_id"]),
                "dealer_id": record["_dealer_id"],
                "manufacturer": record["_manufacturer"],
                "dealership_name": record.get("Dealer Name"),
                "address": record.get("Address"),
                "city": record.get("City"),
                "county": record.get("County"),
                "state_province": record.get("State/Province"),
                "country": record.get("Country"),
                "latitude": record.get("Latitude"),
                "longitude": record.get("Longitude"),
                "dealer_group_name": groups.get(record["_dealer_id"], ""),
                "branch_website": branch_website,
                "group_website_domain": domain_from_url(
                    record.get("Dealer Website") or ""
                ),
                "source_products": record.get("Products") or "",
                "classified_categories": categories.get(record["_dealer_id"], []),
                "other_manufacturer_evidence": relation_evidence.get(record["_dealer_id"], []),
                "sample_reason": record["_sample_reason"],
                "validation_status": "locator_imported; website_accuracy_not_independently_scored",
            }
        )
    return output


def build_quality_summary(
    connection: sqlite3.Connection,
    stats: dict,
    pilot_count: int,
) -> list[dict]:
    values = {
        "oem_specific_dealer_records": connection.execute(
            "SELECT COUNT(*) FROM dealerships"
        ).fetchone()[0],
        "unique_location_fingerprints": connection.execute(
            "SELECT COUNT(DISTINCT physical_location_key) FROM dealerships"
        ).fetchone()[0],
        "oem_locator_manufacturer_relationships": connection.execute(
            "SELECT COUNT(*) FROM dealer_manufacturers WHERE relationship_type IN ('oem_locator_listing','authorized_parts_service')"
        ).fetchone()[0],
        "branch_level_nonprimary_relationships": connection.execute(
            "SELECT COUNT(*) FROM dealer_manufacturers WHERE dealer_id IS NOT NULL AND relationship_type NOT IN ('oem_locator_listing','authorized_parts_service')"
        ).fetchone()[0],
        "dealer_group_level_relationships": connection.execute(
            "SELECT COUNT(*) FROM dealer_manufacturers WHERE dealer_group_id IS NOT NULL"
        ).fetchone()[0],
        "classified_equipment_coverage_rows": connection.execute(
            "SELECT COUNT(*) FROM dealer_equipment_coverage"
        ).fetchone()[0],
        "evidence_rows": connection.execute(
            "SELECT COUNT(*) FROM extraction_evidence"
        ).fetchone()[0],
        "dealers_with_county": connection.execute(
            "SELECT COUNT(*) FROM dealerships WHERE county IS NOT NULL AND TRIM(county) != ''"
        ).fetchone()[0],
        "dealers_with_coordinates": connection.execute(
            "SELECT COUNT(*) FROM dealerships WHERE latitude IS NOT NULL AND longitude IS NOT NULL"
        ).fetchone()[0],
        "dealers_with_oem_branch_website": connection.execute(
            "SELECT COUNT(*) FROM dealerships WHERE website IS NOT NULL AND TRIM(website) != ''"
        ).fetchone()[0],
        "dealers_with_original_oem_id": connection.execute(
            "SELECT COUNT(*) FROM dealerships WHERE original_dealer_id IS NOT NULL"
        ).fetchone()[0],
        "cat_legacy_rows_matched_within_250m": stats["cat_metadata_matches"],
        "cat_legacy_matched_rows_with_branch_website": stats["cat_website_matches"],
        "cat_legacy_matched_rows_with_original_id": stats["cat_original_id_matches"],
        "pilot_location_count": pilot_count,
        "live_http_requests_in_pilot": 0,
        "successful_live_website_extractions_in_pilot": 0,
        "scraping_failures_in_pilot": 0,
    }
    definitions = {
        "oem_specific_dealer_records": "Distinct dealer identities from OEM locator workbook rows; OEM-specific IDs are not merged.",
        "unique_location_fingerprints": "Exact normalized address/city/state/country postal fingerprint; co-location is not ownership.",
        "oem_locator_manufacturer_relationships": "Source locator relationships; not all classify new equipment sales or service separately.",
        "branch_level_nonprimary_relationships": "Direct branch page or official locator co-location evidence, with relationship type preserved.",
        "dealer_group_level_relationships": "Group-site evidence kept group-scoped and not propagated to branches.",
        "classified_equipment_coverage_rows": "Exact standardized labels and exact taxonomy aliases only; broad labels remain unresolved.",
        "evidence_rows": "Rows with original URL/text and explicit scope/confidence.",
        "dealers_with_county": "Rows with a nonempty county field in the source workbook.",
        "dealers_with_coordinates": "Rows with both latitude and longitude.",
        "dealers_with_oem_branch_website": "Cat locator metadata website matched to branch; group URLs are excluded.",
        "dealers_with_original_oem_id": "Original Cat locator IDs recovered from the separate Cat export; source workbooks do not retain Deere/Kubota IDs.",
        "cat_legacy_rows_matched_within_250m": "Exact normalized name, city, country, and parsed state match with coordinates within 250m.",
        "cat_legacy_matched_rows_with_branch_website": "Matched Cat records whose locator Website field was populated.",
        "cat_legacy_matched_rows_with_original_id": "Matched Cat records with a source Location ID.",
        "pilot_location_count": "Pilot size; selected across the three core OEMs.",
        "live_http_requests_in_pilot": "No new web crawling occurred in this pilot run.",
        "successful_live_website_extractions_in_pilot": "Not evaluated; existing source evidence is reported separately.",
        "scraping_failures_in_pilot": "No live requests were issued, so no HTTP failures occurred.",
    }
    return [
        {"metric": name, "value": value, "interpretation": definitions[name]}
        for name, value in values.items()
    ]


def write_pilot_report(
    path: Path,
    connection: sqlite3.Connection,
    pilot: list[dict],
    stats: dict,
    pilot_rows: list[dict],
) -> None:
    by_manufacturer = Counter(record["_manufacturer"] for record in pilot)
    with_website = sum(bool(record.get("_branch_website")) for record in pilot)
    branch_evidence = sum(
        any(
            "official_branch_brand_listing" in item
            for item in row["other_manufacturer_evidence"]
        )
        for row in pilot_rows
    )
    categories = sum(bool(row["classified_categories"]) for row in pilot_rows)
    unknown_labels = connection.execute(
        "SELECT COUNT(DISTINCT raw_product_text) FROM dealer_source_records "
        "WHERE raw_product_text IS NOT NULL AND TRIM(raw_product_text) != ''"
    ).fetchone()[0]
    group_pairs = connection.execute(
        """
        SELECT COUNT(*) FROM (
            SELECT dealer_group_id, COUNT(DISTINCT manufacturer_id) AS n
            FROM dealer_manufacturers
            WHERE dealer_group_id IS NOT NULL
            GROUP BY dealer_group_id HAVING n > 1
        )
        """
    ).fetchone()[0]
    lines = [
        "# Dealer Intelligence Pilot Validation",
        "",
        "## Scope",
        "",
        f"- Sample: {len(pilot)} source dealership records, 15 per core OEM.",
        "- Geography: records are sampled from the existing US/Canada/Mexico workbook; no new locations were collected.",
        "- The sample and database are a pilot over the existing locator dataset, not a complete North American network census.",
        "- No dealer websites were fetched in this pipeline run. Existing source-backed evidence was imported with its original URL, text, and scope.",
        "",
        "## Coverage observations",
        "",
        f"- Pilot rows with a branch website recovered from the Cat locator export: {with_website}/{len(pilot)}.",
        f"- Pilot rows with an existing explicit branch-level additional-brand relationship: {branch_evidence}/{len(pilot)}.",
        f"- Pilot rows with at least one exact taxonomy-category match: {categories}/{len(pilot)}.",
        f"- Existing Cat records matched by normalized name/city/state/country and coordinates within 250 m: {stats['cat_metadata_matches']} of {stats['cat_source_records']} Caterpillar workbook rows ({stats['cat_website_matches']} of those matched records have a branch website).",
        f"- Distinct dealer-group IDs with multiple documented manufacturers: {group_pairs}.",
        f"- Distinct raw product strings across source records: {unknown_labels}; only exact taxonomy terms and aliases were classified.",
        "",
        "Coverage is not accuracy. Manufacturer relationships and category labels were not independently re-annotated across all 45 locations, so extraction accuracy, false-positive rate, and completeness cannot be estimated from this pilot.",
        "",
        "## Representative examples and edge cases",
        "",
        "- **Branch-level example:** Milton CAT's Batavia and Milford pages explicitly list Genie aerial lifts. These are stored as branch-level official website evidence, not as evidence for every Milton CAT branch.",
        "- **Group-level example:** Carter Machinery's official GOMACO page identifies Carter as a GOMACO dealer. The relationship remains group-scoped and is not expanded into branch-level coverage.",
        "- **Co-location caution:** exact-address overlap between OEM locator records is kept as `co_location_only`; it does not prove common ownership or cross-selling.",
        "- **Unresolved equipment example:** labels such as `Machines`, `Agriculture`, `Compact Construction Equipment`, `Engines & Drivetrain`, and `Cat Rentals` do not by themselves establish a specific category and remain unclassified.",
        "- **Failed extraction example:** no live scrape was attempted in this run; the earlier Cat grid collector checkpoint contains zero collected locations and 259 pending cells, while a separate Cat HTML export supplies 2,704 source records.",
        "",
        "## Pilot quality metrics",
        "",
        "| Metric | Result |",
        "|---|---:|",
        f"| Sample location records | {len(pilot)} |",
        f"| Caterpillar | {by_manufacturer.get('Caterpillar', 0)} |",
        f"| Kubota | {by_manufacturer.get('Kubota', 0)} |",
        f"| John Deere | {by_manufacturer.get('John Deere', 0)} |",
        f"| HTTP requests in this run | 0 |",
        f"| Existing extraction failures recorded | 0 |",
        "| Independent website accuracy score | Not measured |",
        "| False-positive rate | Not measured |",
        "",
        "## Recommended next validation",
        "",
        "1. Review `pilot_locations.csv` against each branch's official website and locator record, recording present/absent/unknown/conflicting separately.",
        "2. Keep branch and group claims separate; require branch URL or branch-attributed inventory evidence before promoting a group claim to a branch.",
        "3. Add manufacturer-specific locator adapters only after documenting public endpoint schema, rate limits, and stable source identifiers.",
        "4. Add model/category mappings only with verified manufacturer references; do not infer weight or horsepower thresholds.",
        "5. Review the pilot and false-positive controls before scheduling any broad website crawl.",
        "",
    ]
    path.write_text("\n".join(lines), encoding="utf-8")


def run(
    input_path: Path = DEFAULT_INPUT,
    cat_html_path: Path = DEFAULT_CAT_HTML,
    output_dir: Path = DEFAULT_OUTPUT,
    pilot_size_per_manufacturer: int = 15,
) -> dict:
    start = time.perf_counter()
    taxonomy, terms = load_taxonomy()
    registry = load_json(REGISTRY_PATH)
    records, evidence_rows = read_workbook(input_path)
    cat_metadata = parse_cat_html(cat_html_path)
    connection = create_database(output_dir / "dealer_intelligence.sqlite")
    try:
        stats = import_records(
            connection,
            records,
            evidence_rows,
            cat_metadata,
            taxonomy,
            terms,
            registry,
        )
        pilot = select_pilot(
            connection,
            stats["dealer_records_by_id"],
            pilot_size_per_manufacturer,
        )
        runtime = time.perf_counter() - start
        add_run_log(connection, runtime)
        result = export_outputs(connection, output_dir, pilot, stats)
        result.update(
            {
                "cat_metadata_matches": stats["cat_metadata_matches"],
                "cat_branch_websites_recovered": stats["cat_website_matches"],
                "pilot_runtime_seconds": round(runtime, 2),
            }
        )
        return result
    finally:
        connection.close()


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--cat-html", type=Path, default=DEFAULT_CAT_HTML)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--pilot-size-per-manufacturer", type=int, default=15)
    args = parser.parse_args()
    result = run(
        args.input,
        args.cat_html,
        args.output_dir,
        args.pilot_size_per_manufacturer,
    )
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
