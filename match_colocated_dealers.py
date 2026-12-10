"""Find dealer locations listed by more than one manufacturer and fill Other Manufacturers.

Two listings from different manufacturers are treated as the same dealership location when:
  1. their normalized street addresses match in the same city or postal code
     (and their coordinates, if both present, are within 2 km), or
  2. they are within 150 m and the dealer names are clearly similar, or
  3. they are within 150 m and the street number and street name match.

Listings within 150 m that meet none of these, same-address listings whose coordinates
disagree, and similar names 150-1000 m apart are written to a review sheet but are not
used to fill Other Manufacturers.

Output (in the workbook, after a backup):
  * All Dealers and the per-brand sheets: Other Manufacturers (comma-separated) and a
    Match Basis column explaining each manufacturer listed.
  * Co-location Matches: every confirmed pair with its basis and distance.
  * Co-location Review: possible matches that were not used.
  * Co-location Method: the rules above.

Usage:
    python match_colocated_dealers.py --dry-run
    python match_colocated_dealers.py
"""

from __future__ import annotations

import argparse
import math
import os
import re
import shutil
import sys
import tempfile
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
BACKUP_DIR = ROOT / "archive" / "previous_workbooks"
RUN_LOG = ROOT / "colocation_run.log"

NEAR_METRES = 150.0
ADDRESS_CONFLICT_METRES = 2000.0
NAME_REVIEW_METRES = 1000.0
NAME_SIMILARITY = 0.85
MATCH_BASIS = "Match Basis"
OTHER = "Other Manufacturers"
MATCH_SHEET = "Co-location Matches"
REVIEW_SHEET = "Co-location Review"
METHOD_SHEET = "Co-location Method"
NEW_SHEETS = {MATCH_SHEET, REVIEW_SHEET, METHOD_SHEET}

# --------------------------------------------------------------------------
# Normalization
# --------------------------------------------------------------------------
STREET_WORDS = {
    "street": "st", "str": "st", "avenue": "ave", "av": "ave", "road": "rd",
    "drive": "dr", "drv": "dr", "highway": "hwy", "hiway": "hwy", "hwy": "hwy",
    "boulevard": "blvd", "boul": "blvd", "lane": "ln", "court": "ct", "parkway": "pkwy",
    "place": "pl", "circle": "cir", "trail": "trl", "terrace": "ter", "square": "sq",
    "route": "rte", "rt": "rte", "freeway": "fwy", "expressway": "expy",
    "turnpike": "tpke", "pike": "pike", "way": "way", "center": "ctr", "centre": "ctr",
    "crescent": "cres", "chemin": "ch", "mount": "mt", "saint": "st", "ste": "ste",
    "north": "n", "south": "s", "east": "e", "west": "w", "northeast": "ne",
    "northwest": "nw", "southeast": "se", "southwest": "sw", "nord": "n", "sud": "s",
    "est": "e", "ouest": "o", "first": "1st", "second": "2nd", "third": "3rd",
    "fourth": "4th", "fifth": "5th",
}
PHRASES = (
    (r"\bu\s*s\s+(hwy|highway|route|rte)\b", "hwy"),
    (r"\bstate\s+(hwy|highway|route|rte|road|rd)\b", "hwy"),
    (r"\b(county|co)\s+(road|rd)\b", "cr"),
    (r"\b(farm\s+to\s+market|fm\s+road)\b", "fm"),
    (r"\b(rural\s+route|rr)\b", "rr"),
)
UNIT_WORDS = {"suite", "ste", "unit", "apt", "bldg", "building", "room", "rm", "space",
              "lot", "bay", "dept", "floor", "fl"}
DIRECTIONS = {"n", "s", "e", "w", "ne", "nw", "se", "sw", "o"}
SUFFIXES = {"st", "ave", "rd", "dr", "hwy", "blvd", "ln", "ct", "pkwy", "pl", "cir", "trl",
            "ter", "sq", "rte", "fwy", "expy", "tpke", "pike", "way", "ctr", "cres", "ch"}


def fold(text: object) -> str:
    text = unicodedata.normalize("NFKD", str(text or ""))
    text = "".join(c for c in text if not unicodedata.combining(c))
    return text.casefold().replace("’", "'")


def normalize_address(address: object) -> str:
    text = fold(address)
    text = re.sub(r"\bp\.?\s*o\.?\s*box\s*\w+", " ", text)  # PO boxes are mailing, not location
    text = re.sub(r"#\s*\w+", " ", text)
    text = re.sub(r"\b([ns])\.\s*([ew])\.?(?=\W|$)", r"\1\2", text)  # "S.E." -> "se"
    text = re.sub(r"[^a-z0-9]+", " ", text)
    for pattern, replacement in PHRASES:
        text = re.sub(pattern, replacement, text)
    tokens = text.split()
    result = []
    skip_next = False
    for token in tokens:
        if skip_next:
            skip_next = False
            continue
        if token in UNIT_WORDS:
            skip_next = True
            continue
        result.append(STREET_WORDS.get(token, token))
    return " ".join(result)


def street_parts(normalized: str) -> tuple[str, set[str]]:
    """House number and the distinctive street-name tokens."""
    tokens = normalized.split()
    number = ""
    for index, token in enumerate(tokens):
        if re.fullmatch(r"\d+[a-z]?", token):
            number = token
            rest = tokens[index + 1:]
            break
    else:
        rest = tokens
    core = {strip_ordinal(t) for t in rest if t not in DIRECTIONS and t not in SUFFIXES}
    return number, core


def strip_ordinal(token: str) -> str:
    return re.sub(r"^(\d+)(st|nd|rd|th)$", r"\1", token)


def address_key(normalized: str) -> str:
    """Street number plus the remaining words in any order, without Street/Ave-type words.

    "1202 East Main" and "1202 E Main Street" match; "11560 42 Street SE" and
    "11560 SE 42nd St" match; "100 N Main" and "100 S Main" do not.
    """
    tokens = normalized.split()
    if not tokens or not re.fullmatch(r"\d+[a-z]?", tokens[0]):
        return ""
    rest = sorted(strip_ordinal(t) for t in tokens[1:] if t not in SUFFIXES)
    return " ".join([tokens[0], *rest]) if rest else ""


def normalize_postal(postal: object, country: str) -> str:
    text = re.sub(r"[^A-Z0-9]", "", str(postal or "").upper())
    if country == "United States":
        return text[:5].zfill(5) if text[:5].isdigit() and len(text) >= 4 else ""
    return text


GENERIC_NAME_WORDS = {
    "inc", "llc", "ltd", "ltee", "co", "corp", "company", "corporation", "the", "and",
    "of", "a", "de", "du", "la", "le", "les", "et", "enr", "dba", "lp", "llp", "pllc",
    "equipment", "equip", "sales", "sale", "service", "services", "svc", "implement",
    "implements", "tractor", "tractors", "supply", "supplies", "farm", "power", "outdoor",
    "outdoors", "rental", "rentals", "rent", "machinery", "machine", "lawn", "garden",
    "motorsports", "motorsport", "powersports", "center", "centre", "ctr", "store",
    "group", "products", "mower", "mowers", "repair", "small", "engine", "engines",
    "ag", "agri", "agricultural", "turf", "hardware", "marine", "and", "parts", "shop",
}


class NameNormalizer:
    def __init__(self, manufacturers: set[str]):
        brand_words = set()
        for name in manufacturers:
            brand_words.update(re.findall(r"[a-z0-9]+", fold(name)))
        brand_words.update({"cat", "deere", "john", "jd", "case", "ce", "new", "holland"})
        self.drop = GENERIC_NAME_WORDS | brand_words
        self.cache: dict[str, tuple[str, frozenset[str]]] = {}

    def __call__(self, name: object) -> tuple[str, frozenset[str]]:
        key = str(name or "")
        if key not in self.cache:
            text = re.sub(r"[^a-z0-9]+", " ", fold(key).replace("&", " and "))
            tokens = text.split()
            core = [t for t in tokens if t not in self.drop and len(t) > 1]
            if not core:
                core = [t for t in tokens if t not in {"inc", "llc", "ltd", "co", "the"}]
            self.cache[key] = (" ".join(core), frozenset(core))
        return self.cache[key]


def name_similarity(a: tuple[str, frozenset[str]], b: tuple[str, frozenset[str]],
                    place_words: frozenset[str] = frozenset()) -> float:
    """Similarity of the distinctive name words; town names ("Bobcat of Carnesville") are
    ignored when both names still have other words left."""
    text_a, set_a = a
    text_b, set_b = b
    if place_words:
        trimmed_a, trimmed_b = set_a - place_words, set_b - place_words
        if trimmed_a and trimmed_b:
            set_a, set_b = frozenset(trimmed_a), frozenset(trimmed_b)
            text_a = " ".join(t for t in text_a.split() if t not in place_words)
            text_b = " ".join(t for t in text_b.split() if t not in place_words)
        elif trimmed_a != trimmed_b:
            return 0.0  # one name is only a town name: not evidence of the same dealer
    if not text_a or not text_b:
        return 0.0
    ratio = SequenceMatcher(None, text_a, text_b).ratio()
    small, large = (set_a, set_b) if len(set_a) <= len(set_b) else (set_b, set_a)
    if small and small <= large and any(len(t) >= 4 for t in small):
        ratio = max(ratio, 0.9)
    return ratio


def metres_between(lat1, lon1, lat2, lon2) -> float:
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = p2 - p1, math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * 6_371_008.8 * math.asin(min(1.0, math.sqrt(a)))


def to_float(value) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


# --------------------------------------------------------------------------
# Matching
# --------------------------------------------------------------------------
class Listing:
    __slots__ = ("index", "manufacturer", "name", "address", "city", "country", "postal",
                 "lat", "lon", "norm_address", "number", "street", "norm_name", "city_key",
                 "addr_key")

    def __init__(self, index: int, record: dict, names: NameNormalizer):
        self.index = index
        self.manufacturer = str(record.get("Manufacturer") or "").strip()
        self.name = str(record.get("Dealer Name") or "").strip()
        self.address = str(record.get("Address") or "").strip()
        self.city = str(record.get("City") or "").strip()
        self.country = str(record.get("Country") or "").strip()
        self.postal = normalize_postal(record.get("ZIP/Postal Code"), self.country)
        lat, lon = to_float(record.get("Latitude")), to_float(record.get("Longitude"))
        valid = lat is not None and lon is not None and -90 <= lat <= 90 and -180 <= lon <= 180
        self.lat, self.lon = (lat, lon) if valid else (None, None)
        self.norm_address = normalize_address(self.address)
        self.number, self.street = street_parts(self.norm_address)
        self.addr_key = address_key(self.norm_address)
        self.norm_name = names(self.name)
        self.city_key = re.sub(r"[^a-z0-9]", "", fold(self.city))

    def has_coords(self) -> bool:
        return self.lat is not None

    def usable_address(self) -> bool:
        return bool(re.search(r"\d", self.norm_address)) and len(self.norm_address.split()) >= 2


def pair_record(a: Listing, b: Listing, basis: str, metres: float | None, similarity: float,
                reason: str = "") -> dict:
    return {
        "Manufacturer A": a.manufacturer, "Dealer A": a.name, "Address A": a.address,
        "City A": a.city, "Manufacturer B": b.manufacturer, "Dealer B": b.name,
        "Address B": b.address, "City B": b.city, "Country": a.country,
        "Distance Meters": round(metres, 1) if metres is not None else None,
        "Name Similarity": round(similarity, 2), "Basis": basis, "Review Reason": reason,
        "_a": a.index, "_b": b.index,
    }


def find_pairs(listings: list[Listing]) -> tuple[list[dict], list[dict]]:
    confirmed: list[dict] = []
    review: list[dict] = []
    seen: set[tuple[int, int]] = set()

    def evaluate(a: Listing, b: Listing) -> None:
        if a.manufacturer == b.manufacturer or a.country != b.country:
            return
        key = (min(a.index, b.index), max(a.index, b.index))
        if key in seen:
            return
        seen.add(key)
        metres = (metres_between(a.lat, a.lon, b.lat, b.lon)
                  if a.has_coords() and b.has_coords() else None)
        place_words = frozenset(re.findall(r"[a-z0-9]+", fold(a.city))) | frozenset(
            re.findall(r"[a-z0-9]+", fold(b.city)))
        similarity = name_similarity(a.norm_name, b.norm_name, place_words)
        same_place = bool(a.postal and a.postal == b.postal) or bool(
            a.city_key and a.city_key == b.city_key)
        same_address = a.usable_address() and (
            a.norm_address == b.norm_address or bool(a.addr_key and a.addr_key == b.addr_key))
        if same_address and same_place:
            if metres is not None and metres > ADDRESS_CONFLICT_METRES:
                if similarity >= NAME_SIMILARITY:
                    # Same address and same dealer: one locator's coordinates are off.
                    confirmed.append(pair_record(
                        a, b, f"Same address and dealer name (coordinates "
                              f"{metres / 1000:.1f} km apart)", metres, similarity))
                else:
                    review.append(pair_record(
                        a, b, "", metres, similarity,
                        f"Same address text but coordinates are {metres / 1000:.1f} km apart"))
            elif similarity < 0.5:
                confirmed.append(pair_record(
                    a, b, "Same address (different dealer names)", metres, similarity))
            else:
                confirmed.append(pair_record(a, b, "Same address", metres, similarity))
            return
        if metres is None:
            return
        same_street_number = bool(a.number and a.number == b.number and a.street & b.street)
        if (NEAR_METRES < metres <= NAME_REVIEW_METRES and similarity >= NAME_SIMILARITY
                and same_street_number):
            confirmed.append(pair_record(
                a, b, f"Same dealer name and street number, {metres:.0f} m apart", metres,
                similarity))
            return
        if metres <= NEAR_METRES:
            if similarity >= NAME_SIMILARITY:
                confirmed.append(pair_record(
                    a, b, f"Similar dealer name within {metres:.0f} m", metres, similarity))
            elif same_street_number:
                confirmed.append(pair_record(
                    a, b, f"Same street number and street within {metres:.0f} m", metres,
                    similarity))
            else:
                review.append(pair_record(
                    a, b, "", metres, similarity,
                    f"Within {metres:.0f} m but dealer name and address differ"))
        elif metres <= NAME_REVIEW_METRES and similarity >= NAME_SIMILARITY:
            review.append(pair_record(
                a, b, "", metres, similarity,
                f"Similar dealer name but {metres:.0f} m apart"))

    # Same normalized address.
    by_address: dict[tuple[str, str], list[Listing]] = defaultdict(list)
    for listing in listings:
        if listing.usable_address():
            by_address[(listing.country, listing.norm_address)].append(listing)
            if listing.addr_key:
                by_address[(listing.country, "key:" + listing.addr_key)].append(listing)
    for group in by_address.values():
        for i, a in enumerate(group):
            for b in group[i + 1:]:
                evaluate(a, b)

    # Spatial neighbours (cells of about 1 km; neighbours checked within 3x3 cells).
    cell = 0.01
    grid: dict[tuple[int, int], list[Listing]] = defaultdict(list)
    for listing in listings:
        if listing.has_coords():
            grid[(math.floor(listing.lat / cell), math.floor(listing.lon / cell))].append(listing)
    for (gy, gx), members in grid.items():
        for dy in (-1, 0, 1):
            for dx in (-1, 0, 1):
                others = grid.get((gy + dy, gx + dx))
                if not others:
                    continue
                for a in members:
                    for b in others:
                        if a.index < b.index:
                            evaluate(a, b)
    return confirmed, review


class UnionFind:
    def __init__(self, size: int):
        self.parent = list(range(size))

    def find(self, item: int) -> int:
        while self.parent[item] != item:
            self.parent[item] = self.parent[self.parent[item]]
            item = self.parent[item]
        return item

    def union(self, a: int, b: int) -> None:
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.parent[rb] = ra


BASIS_RANK = ("Same address", "Similar dealer name", "Same dealer name", "Same street number")


def basis_rank(basis: str) -> int:
    for rank, prefix in enumerate(BASIS_RANK):
        if basis.startswith(prefix):
            return rank
    return len(BASIS_RANK)


def assign(listings: list[Listing], confirmed: list[dict]) -> tuple[list[str], list[str], dict]:
    uf = UnionFind(len(listings))
    direct: dict[int, dict[str, str]] = defaultdict(dict)
    for pair in confirmed:
        a, b = pair["_a"], pair["_b"]
        uf.union(a, b)
        for this, other in ((a, b), (b, a)):
            manufacturer = listings[other].manufacturer
            current = direct[this].get(manufacturer)
            if current is None or basis_rank(pair["Basis"]) < basis_rank(current):
                direct[this][manufacturer] = pair["Basis"]
    clusters: dict[int, list[int]] = defaultdict(list)
    for listing in listings:
        clusters[uf.find(listing.index)].append(listing.index)

    other_values = [""] * len(listings)
    basis_values = [""] * len(listings)
    wide_clusters = 0
    for members in clusters.values():
        if len(members) < 2:
            continue
        coords = [(listings[i].lat, listings[i].lon) for i in members if listings[i].has_coords()]
        spread = max((metres_between(*p, *q) for p in coords for q in coords), default=0.0) \
            if len(coords) <= 60 else 0.0
        if spread > 500:
            wide_clusters += 1
        manufacturers = {listings[i].manufacturer for i in members}
        for i in members:
            others = sorted(manufacturers - {listings[i].manufacturer}, key=str.casefold)
            if not others:
                continue
            other_values[i] = ", ".join(others)
            parts = []
            for manufacturer in others:
                basis = direct[i].get(manufacturer, "Linked through another listing at this location")
                parts.append(f"{manufacturer}: {basis}")
            basis_values[i] = "; ".join(parts)
    stats = {
        "locations_with_2plus_manufacturers": sum(
            1 for m in clusters.values()
            if len({listings[i].manufacturer for i in m}) > 1),
        "clusters_spanning_over_500m": wide_clusters,
    }
    return other_values, basis_values, stats


# --------------------------------------------------------------------------
# Workbook
# --------------------------------------------------------------------------
def style(sheet) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    for column in sheet.columns:
        width = max((len(str(c.value or "")) for c in column[:300]), default=12)
        sheet.column_dimensions[column[0].column_letter].width = min(max(width + 2, 12), 60)


PAIR_COLUMNS = ["Manufacturer A", "Dealer A", "Address A", "City A", "Manufacturer B",
                "Dealer B", "Address B", "City B", "Country", "Distance Meters",
                "Name Similarity"]

IDENTITY = ("Manufacturer", "Dealer Name", "Address", "City", "Latitude", "Longitude")


def identity(values: dict) -> tuple:
    return tuple(str(values.get(c) if values.get(c) is not None else "") for c in IDENTITY)


def ensure_column(sheet, header: str, after: str) -> int:
    headers = [c.value for c in sheet[1]]
    if header in headers:
        return headers.index(header) + 1
    column = len(headers) + 1
    sheet.cell(row=1, column=column, value=header)
    return column


def write_method(sheet, counts: dict) -> None:
    sheet.append(["Item", "Detail"])
    rows = [
        ("Purpose", "Shows which manufacturers list the same dealership location in their "
                    "official dealer locators. Other Manufacturers lists the other brands whose "
                    "locator lists that location; Match Basis explains each one."),
        ("Rule 1: same address", "Street addresses match in the same city or postal code after "
                                 "normalization: case, punctuation, abbreviations (Street/St, "
                                 "North/N, Highway/Hwy), suite/unit and PO box removed, "
                                 "Street/Ave-type words and word order ignored, 42nd = 42. "
                                 "Labelled 'different dealer names' when the names have little "
                                 "in common (often a rental store or second brand operating at "
                                 "the same site). If the coordinates are more than "
                                 f"{ADDRESS_CONFLICT_METRES / 1000:.0f} km apart, it is only "
                                 "accepted when the dealer names also match (one locator's "
                                 "coordinates are off); otherwise it goes to review."),
        ("Rule 2: similar name nearby", f"Within {NEAR_METRES:.0f} m and the dealer names are "
                                        f"at least {NAME_SIMILARITY:.0%} similar after removing "
                                        "manufacturer names and generic words (Inc, Equipment, "
                                        "Sales, Tractor, and so on), or one name's distinctive "
                                        "words are contained in the other."),
        ("Rule 3: same street nearby", f"Within {NEAR_METRES:.0f} m with the same street number "
                                       "and a shared street-name word."),
        ("Rule 4: same dealer, small coordinate gap",
         f"{NEAR_METRES:.0f}-{NAME_REVIEW_METRES:.0f} m apart, similar dealer names, and the "
         "same street number with a shared street-name word."),
        ("Linked listings", "Matches are combined, so if listing A matches B and B matches C, "
                            "all three are one location. Match Basis says 'Linked through "
                            "another listing' when the brand was reached that way."),
        ("Not used", f"Listings within {NEAR_METRES:.0f} m with different names and addresses, "
                     "same-address listings with conflicting coordinates, and similar names "
                     f"{NEAR_METRES:.0f}-{NAME_REVIEW_METRES:.0f} m apart are on the "
                     f"{REVIEW_SHEET} sheet and do not change Other Manufacturers."),
        ("Interpretation", "A shared location in two locators means both manufacturers list "
                           "that branch. It does not prove common ownership, and it does not "
                           "cover brands whose locators are not in this workbook."),
        ("Bobcat sheet", "The Bobcat sheet uses a different column layout with no Other "
                         "Manufacturers column; Bobcat rows are covered on All Dealers."),
        ("Results", ", ".join(f"{k.replace('_', ' ')}: {v:,}" for k, v in counts.items())),
    ]
    for row in rows:
        sheet.append(list(row))
    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = 120
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
    for row in sheet.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")


def run(path: Path, dry_run: bool) -> int:
    source = load_workbook(path, read_only=True, data_only=True)
    sheet = source["All Dealers"]
    iterator = sheet.iter_rows(values_only=True)
    headers = list(next(iterator))
    records = [dict(zip(headers, values)) for values in iterator]
    source.close()

    manufacturers = {str(r.get("Manufacturer") or "") for r in records}
    names = NameNormalizer(manufacturers)
    listings = [Listing(i, r, names) for i, r in enumerate(records)]
    confirmed, review = find_pairs(listings)
    other_values, basis_values, stats = assign(listings, confirmed)

    previous = sum(1 for r in records if str(r.get(OTHER) or "").strip())
    counts = {
        "dealer rows": len(records),
        "rows with other manufacturers": sum(1 for v in other_values if v),
        "rows with other manufacturers before": previous,
        "confirmed pairs": len(confirmed),
        "review pairs": len(review),
        **stats,
    }
    basis_counts = Counter(re.sub(r"[\d.]+ (m|km)", "N \\1", p["Basis"]) for p in confirmed)
    review_counts = Counter(re.sub(r"\d+(\.\d+)?", "N", p["Review Reason"]) for p in review)
    by_manufacturer = Counter()
    for listing, value in zip(listings, other_values):
        if value:
            by_manufacturer[listing.manufacturer] += 1
    combo = Counter()
    for listing, value in zip(listings, other_values):
        for other in value.split(", ") if value else []:
            combo[tuple(sorted((listing.manufacturer, other)))] += 1
    print("counts", counts)
    print("confirmed by basis", dict(basis_counts))
    print("review by reason", dict(review_counts))
    print("rows with other manufacturers, by manufacturer", dict(by_manufacturer.most_common()))
    print("top manufacturer pairs (row count)", combo.most_common(25))
    import random
    rng = random.Random(7)
    for label in ("Same address (different", "Same address and dealer name",
                  "Similar dealer name", "Same dealer name and street", "Same street number"):
        group = [p for p in confirmed if p["Basis"].startswith(label)]
        print(f"sample confirmed: {label} ({len(group)})")
        for p in rng.sample(group, min(25, len(group))):
            print("  ", p["Manufacturer A"], "|", p["Dealer A"], "|", p["Address A"], "||",
                  p["Manufacturer B"], "|", p["Dealer B"], "|", p["Address B"], "|",
                  p["City A"], "/", p["City B"], "|", p["Distance Meters"], "m |",
                  p["Name Similarity"])
    for label in ("Within", "Similar dealer name but", "Same address text"):
        group = [p for p in review if p["Review Reason"].startswith(label)]
        print(f"sample review: {label} ({len(group)})")
        for p in rng.sample(group, min(15, len(group))):
            print("  ", p["Manufacturer A"], "|", p["Dealer A"], "|", p["Address A"], "||",
                  p["Manufacturer B"], "|", p["Dealer B"], "|", p["Address B"], "|",
                  p["Distance Meters"], "m |", p["Name Similarity"])
    if dry_run:
        print("dry run: workbook not written")
        return 0

    lock = path.parent / f"~${path.name}"
    if lock.exists():
        print(f"LOCKED: {lock} exists; close the workbook in Excel and rerun. Nothing written.")
        return 2

    value_by_identity: dict[tuple, tuple[str, str]] = {}
    for record, other, basis in zip(records, other_values, basis_values):
        value_by_identity[identity(record)] = (other, basis)

    workbook = load_workbook(path)
    updated_sheets = {}
    for ws in workbook.worksheets:
        if ws.title in NEW_SHEETS:
            continue
        ws_headers = [c.value for c in ws[1]]
        if OTHER not in ws_headers or "Manufacturer" not in ws_headers:
            continue
        other_col = ws_headers.index(OTHER) + 1
        basis_col = ensure_column(ws, MATCH_BASIS, OTHER)
        index = {h: i for i, h in enumerate(ws_headers)}
        changed = 0
        for row in ws.iter_rows(min_row=2):
            values = {h: row[i].value for h, i in index.items() if i < len(row)}
            other, basis = value_by_identity.get(identity(values), ("", ""))
            ws.cell(row=row[0].row, column=other_col, value=other or None)
            ws.cell(row=row[0].row, column=basis_col, value=basis or None)
            changed += bool(other)
        updated_sheets[ws.title] = changed
        ws.column_dimensions[ws.cell(row=1, column=basis_col).column_letter].width = 60
        cell = ws.cell(row=1, column=basis_col)
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        ws.auto_filter.ref = ws.dimensions
    print("rows with other manufacturers by sheet", updated_sheets)

    for title in NEW_SHEETS:
        if title in workbook.sheetnames:
            workbook.remove(workbook[title])
    match_sheet = workbook.create_sheet(MATCH_SHEET)
    match_sheet.append(PAIR_COLUMNS + ["Basis"])
    for pair in sorted(confirmed, key=lambda p: (p["Country"], p["City A"], p["Dealer A"])):
        match_sheet.append([pair[c] for c in PAIR_COLUMNS] + [pair["Basis"]])
    style(match_sheet)
    review_sheet = workbook.create_sheet(REVIEW_SHEET)
    review_sheet.append(PAIR_COLUMNS + ["Review Reason"])
    for pair in sorted(review, key=lambda p: (p["Country"], p["City A"], p["Dealer A"])):
        review_sheet.append([pair[c] for c in PAIR_COLUMNS] + [pair["Review Reason"]])
    style(review_sheet)
    write_method(workbook.create_sheet(METHOD_SHEET), counts)

    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup = BACKUP_DIR / f"{path.stem}_before_colocation_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    handle, tmp_name = tempfile.mkstemp(prefix=f".{path.stem}_", suffix=".tmp.xlsx",
                                        dir=path.parent)
    os.close(handle)
    tmp = Path(tmp_name)
    try:
        workbook.save(tmp)
        workbook.close()
        verify(path, tmp)
        shutil.copy2(path, backup)
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            tmp.unlink()
    print("updated", path, "backup", backup)
    return 0


def verify(original: Path, updated: Path) -> None:
    """Every pre-existing cell outside Other Manufacturers / Match Basis is unchanged."""
    a_book = load_workbook(original, read_only=True, data_only=True)
    b_book = load_workbook(updated, read_only=True, data_only=True)
    for title in a_book.sheetnames:
        if title in NEW_SHEETS:
            continue
        a_rows = list(a_book[title].iter_rows(values_only=True))
        b_rows = list(b_book[title].iter_rows(values_only=True))
        if len(a_rows) != len(b_rows):
            raise ValueError(f"{title}: row count changed")
        header = list(a_rows[0]) if a_rows else []
        skip = {header.index(c) for c in (OTHER, MATCH_BASIS) if c in header}
        for ra, rb in zip(a_rows, b_rows):
            for i, value in enumerate(ra):
                if i in skip:
                    continue
                if (rb[i] if i < len(rb) else None) != value:
                    raise ValueError(f"{title}: a cell outside Other Manufacturers changed")
    a_book.close()
    b_book.close()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--workbook", type=Path, default=WORKBOOK)
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    return run(args.workbook, args.dry_run)


if __name__ == "__main__":
    import traceback

    log = open(RUN_LOG, "w", encoding="utf-8", buffering=1)
    sys.stdout = sys.stderr = log
    try:
        code = main()
    except Exception:
        traceback.print_exc()
        code = 1
    print(f"EXIT {code}")
    log.close()
    sys.exit(code)
