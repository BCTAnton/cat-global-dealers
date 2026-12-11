"""Collect Yanmar and CASE Construction Equipment North American dealer locations.

Yanmar: compact equipment (category 5000) dealer feed, fetched with an in-page
fetch() inside a real Edge session (the feed returns HTTP 403 to direct requests);
falls back to the saved raw JSON when the live refresh fails.

CASE: public dealer-by-geo-code API (20 results within ~200 miles per call), swept
with an adaptive grid over the US and Canada.

Usage:
    python collect_yanmar_case.py                 # collect + update the workbook
    python collect_yanmar_case.py --skip-workbook # collect CSVs only
    python collect_yanmar_case.py --workbook-only # update workbook from the CSVs
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import re
import shutil
import subprocess
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import load_workbook

import collect_dealer_locations as core
import collect_na_ce_locations as na_ce
from collect_na_ce_locations import (
    MAIN_COLUMNS,
    deduplicate,
    geocode_missing_rows,
    make_row,
    overlap_helper,
    save_workbook,
    write_csv,
)

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
OUTPUT_DIR = ROOT / "na_ce_locations_output"
YANMAR_RAW = OUTPUT_DIR / "yanmar_raw.json"
CASE_CHECKPOINT = OUTPUT_DIR / "case_checkpoint.json"
META_FILE = OUTPUT_DIR / "yanmar_case_meta.json"
LOG_FILE = OUTPUT_DIR / "yanmar_case_log.txt"

YANMAR_PAGE = (
    "https://www.yanmar.com/us/dealerlocator/?cat1=50&cat2=5000&country=us"
)
YANMAR_FEED = "/api/us/dealers.json?category=5000&country={country}"
YANMAR_COUNTRIES = ("us", "ca", "mx")
YANMAR_LOCATOR = "https://www.yanmar.com/us/dealerlocator/"

CASE_URL = "https://www.casece.com/apirequest/dealer-locator/get-dealer-by-geo-code"
CASE_PAGE_ID = "362ef176-7313-467c-b2d1-20d7fb62ecfb"
CASE_LOCATOR = "https://www.casece.com/en-us/northamerica/resources/dealer-locator"
CASE_CAP = 20
CASE_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
CASE_BASE_SPACING = 2.0
CASE_MIN_SPACING = 0.25
CASE_WORKERS = 6
CASE_DELAY = 0.3

US_ZIP = r"\d{5}(?:-\d{4})?"
CA_POSTAL = r"[A-Za-z]\d[A-Za-z][ -]?\d[A-Za-z]\d"
MX_POSTAL = r"\d{5}"
POSTAL_RE = re.compile(rf"^(?P<head>.*?)[,\s]*\b(?P<postal>{US_ZIP}|{CA_POSTAL})$")
STATE_AT_END_RE = re.compile(r"^(?P<head>.*?)[,\s]+(?P<state>[A-Za-z]{2})$")
MEXICO_TAIL_RE = re.compile(r"^(?P<head>.*?),?\s*(?P<state>[^,]+?)\s*,\s*M[eé]xico$", re.I)

def _fold(value: str) -> str:
    decomposed = unicodedata.normalize("NFKD", str(value))
    return "".join(c for c in decomposed if not unicodedata.combining(c)).casefold().strip()


_REGION_NAMES = {_fold(name) for name in core.STATE_NAMES.values()}
_log_lock = threading.Lock()


def log(message: str) -> None:
    line = f"{time.strftime('%H:%M:%S')} {message}"
    with _log_lock:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        with LOG_FILE.open("a", encoding="utf-8") as handle:
            handle.write(line + "\n")


# --------------------------------------------------------------------------
# Yanmar
# --------------------------------------------------------------------------
def parse_yanmar_address(
    address: str,
    country: str,
    zip_field: str = "",
    cover_area: list | None = None,
) -> dict:
    """Split a Yanmar newline-separated address.

    Returns street, city, state, postal and city_only (True when the address held
    no street line, meaning the street has to come from the title/name2 field).
    """
    country = (country or "").lower()
    lines = [part.strip() for part in str(address or "").split("\n") if part.strip()]
    postal = str(zip_field or "").strip()
    state = ""

    if country == "mx":
        if lines:
            match = MEXICO_TAIL_RE.match(lines[-1])
            if match:
                state = match.group("state").strip().rstrip(".")
                head = match.group("head").strip(" ,")
                lines = lines[:-1] + ([head] if head else [])
            elif re.fullmatch(r"(?i)m[eé]xico", lines[-1]):
                lines.pop()
    else:
        # trailing postal code, either its own line or after "City, ST"
        if lines:
            match = POSTAL_RE.match(lines[-1])
            if match and (match.group("head") or len(lines) > 1):
                postal = postal or match.group("postal").upper()
                head = match.group("head").strip(" ,")
                lines = lines[:-1] + ([head] if head else [])
        if lines:
            if re.fullmatch(r"[A-Za-z]{2}", lines[-1]):
                state = lines.pop().upper()
            elif _fold(lines[-1]) in _REGION_NAMES:
                state = lines.pop()
            else:
                match = STATE_AT_END_RE.match(lines[-1])
                if match and match.group("state").isupper():
                    state = match.group("state")
                    lines[-1] = match.group("head").strip(" ,")
        if not state and cover_area:
            state = str(cover_area[0]).strip().upper()

    street = ""
    city = ""
    city_only = False
    if country == "mx":
        if lines:
            street_lines = lines[:-1]
            last = lines[-1]
            if "," in last:
                colonia, city = (part.strip() for part in last.rsplit(",", 1))
                street_lines.append(colonia)
            else:
                city = last
            street = ", ".join(street_lines)
    elif len(lines) >= 2:
        city = lines[-1]
        street = ", ".join(lines[:-1])
    elif len(lines) == 1:
        only = lines[0]
        if re.search(r"\d", only) and "," in only:
            street, city = (part.strip() for part in only.rsplit(",", 1))
        elif re.search(r"\d", only):
            street = only  # street only, no city line
        else:
            city = only
            city_only = True
    return {
        "street": street,
        "city": city,
        "state": state,
        "postal": postal,
        "city_only": city_only,
    }


def domain_name(url: str) -> str:
    host = urlparse(url if "//" in str(url) else f"//{url}").netloc.lower()
    host = re.sub(r"^www\d*\.", "", host)
    label = host.split(".")[0] if host else ""
    return label.replace("-", " ").title()


def yanmar_record_to_row(record: dict) -> tuple[dict | None, str]:
    """Map one raw Yanmar dealer dict to a workbook row.

    Returns (row, log_message). log_message is non-empty when the dealer name or
    address needed a fallback.
    """
    country = str(record.get("country") or record.get("_country_query") or "").lower()
    parsed = parse_yanmar_address(
        record.get("address"),
        country,
        record.get("zip") or "",
        record.get("cover_area"),
    )
    title = str(record.get("title") or "").strip()
    name = str(record.get("name") or title).strip()
    country_note = ""
    if country == "us" and re.fullmatch(CA_POSTAL, parsed["postal"]):
        country = "ca"  # feed lists some Canadian dealers under the US country query
        country_note = "country corrected to Canada from postal code"
    name2 = str(record.get("name2") or "").strip()
    note = country_note
    street = parsed["street"]
    if parsed["city_only"]:
        if name2:
            street = name2
        elif re.search(r"\d", title):
            street = title
            domain = domain_name(record.get("url") or "")
            if domain:
                name = domain
                note += f"; street taken from title; name derived from url domain ({record.get('url')})"
            else:
                note += "; street taken from title; no business name or url available"
        else:
            note += "; address has no street line"
        note = note.lstrip("; ")
    city = parsed["city"]
    if not city and street and " - " in title:
        city = title.rsplit(" - ", 1)[1].strip()
        note = (note + "; " if note else "") + f"city taken from title suffix ({city})"
    if not parsed["state"]:
        note = (note + "; " if note else "") + "state missing"
    if parsed["state"].upper() == "PR" or _fold(parsed["state"]) == "puerto rico":
        return None, "Puerto Rico record excluded (out of US/CA/MX scope)"
    row = make_row(
        "Yanmar",
        name,
        street,
        city,
        parsed["state"],
        country.upper(),
        parsed["postal"],
        record.get("lat"),
        record.get("lng"),
    )
    if row["Country"] not in ("United States", "Canada", "Mexico"):
        return None, f"unsupported country {country!r}"
    return row, note


def fetch_yanmar_live() -> list[dict]:
    """Fetch the category-5000 feed through an in-page fetch() in Edge."""
    from playwright.sync_api import sync_playwright

    records: list[dict] = []
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(channel="msedge", headless=False)
        try:
            page = browser.new_page()
            page.set_default_timeout(60000)
            page.goto(YANMAR_PAGE, wait_until="domcontentloaded")
            page.wait_for_timeout(5000)
            for country in YANMAR_COUNTRIES:
                data = page.evaluate(
                    """async (url) => {
                        const r = await fetch(url, {credentials: 'include'});
                        if (!r.ok) throw new Error('HTTP ' + r.status);
                        return await r.json();
                    }""",
                    YANMAR_FEED.format(country=country),
                )
                if isinstance(data, dict):
                    data = next((v for v in data.values() if isinstance(v, list)), [])
                for item in data:
                    item["_country_query"] = country
                    records.append(item)
        finally:
            browser.close()
    return records


def yanmar_rows(live: bool = True) -> tuple[list[dict], list[dict], dict]:
    """Return (rows, name_issues, meta). meta['source'] is 'live' or 'saved'."""
    records: list[dict] = []
    source = "saved"
    fallback_reason = ""
    if live:
        try:
            records = fetch_yanmar_live()
            if sum(r.get("_country_query") == "us" for r in records) < 100:
                raise RuntimeError(f"live feed looked incomplete ({len(records)} records)")
            YANMAR_RAW.write_text(
                json.dumps(records, ensure_ascii=False, indent=1), encoding="utf-8"
            )
            source = "live"
        except Exception as error:  # noqa: BLE001 - any browser failure falls back
            fallback_reason = f"{type(error).__name__}: {str(error)[:200]}"
            log(f"Yanmar live refresh failed: {fallback_reason}")
            records = []
    if not records:
        records = json.loads(YANMAR_RAW.read_text(encoding="utf-8"))
    rows: list[dict] = []
    issues: list[dict] = []
    for record in records:
        row, note = yanmar_record_to_row(record)
        if note:
            issues.append(
                {
                    "manufacturer": "Yanmar",
                    "stage": "name_or_address",
                    "search_seed": str(record.get("id") or ""),
                    "error": f"{record.get('title')}: {note}",
                }
            )
        if row is not None:
            rows.append(row)
    unique = deduplicate(rows)
    geocode_missing_rows(unique, issues, 0.35)
    for row in unique:
        if not row["State/Province"] and row["Latitude"] is not None:
            try:
                url = na_ce.ARCGIS_GEOCODER_URL + "/reverseGeocode?" + urllib.parse.urlencode(
                    {"location": f"{row['Longitude']},{row['Latitude']}", "f": "json"}
                )
                region = (na_ce.fetch_json(url).get("address") or {}).get("Region", "")
                row["State/Province"] = core.normalized_region(region, row["Country"])
                issues.append(
                    {"manufacturer": "Yanmar", "stage": "state_reverse_geocode",
                     "search_seed": row["Dealer Name"], "error": f"state set to {region}"}
                )
            except Exception as error:  # noqa: BLE001
                issues.append(
                    {"manufacturer": "Yanmar", "stage": "state_reverse_geocode",
                     "search_seed": row["Dealer Name"], "error": str(error)[:200]}
                )
    meta = {
        "source": source,
        "fallback_reason": fallback_reason,
        "raw_records": len(records),
    }
    return unique, issues, meta


# --------------------------------------------------------------------------
# CASE
# --------------------------------------------------------------------------
def case_record_to_row(dealership: dict) -> dict | None:
    """Map a CASE `dealership` dict to a row; None when out of scope or no coords."""
    country = str(dealership.get("countryCode") or "").strip().upper()
    if country not in ("US", "CA"):
        return None
    state = str(dealership.get("shippingStateProv") or "").strip()
    if state.upper() == "PR":
        return None
    address = ", ".join(
        part
        for part in (
            str(dealership.get("shippingAddress1") or "").strip(),
            str(dealership.get("shippingAddress2") or "").strip(),
        )
        if part
    )
    row = make_row(
        "CASE",
        dealership.get("dealerName"),
        address,
        dealership.get("shippingCity"),
        state,
        country,
        dealership.get("shippingZip"),
        dealership.get("latitude"),
        dealership.get("longitude"),
    )
    if row["Latitude"] is None or row["Longitude"] is None:
        return None
    return row


def _frange(start: float, stop: float, step: float):
    value = start
    while value <= stop + 1e-9:
        yield value
        value += step


def case_grid() -> list[tuple[str, float, float, float, float]]:
    """Level-0 points as (country, lat, lon, lat_spacing, lon_spacing)."""
    points: list[tuple[str, float, float, float, float]] = []

    def add(country: str, lat: float, lon: float) -> None:
        lon_spacing = CASE_BASE_SPACING / max(math.cos(math.radians(lat)), 0.3)
        points.append((country, round(lat, 4), round(lon, 4), CASE_BASE_SPACING, lon_spacing))

    for lat in _frange(25.0, 49.0, CASE_BASE_SPACING):
        step = CASE_BASE_SPACING / math.cos(math.radians(lat))
        for lon in _frange(-125.0, -66.5, step):
            if lat < 31 and -96 < lon < -84.5:  # open Gulf of Mexico
                continue
            add("US", lat, lon)
    for lat, lon in (
        (61.2, -149.9), (64.84, -147.72), (58.3, -134.4), (60.5, -150.9),
        (21.3, -157.86), (19.7, -155.1),
    ):
        add("US", lat, lon)
    for lat in _frange(42.0, 60.0, CASE_BASE_SPACING):
        step = CASE_BASE_SPACING / math.cos(math.radians(lat))
        for lon in _frange(-141.0, -52.0, step):
            add("CA", lat, lon)
    for lat, lon in ((60.72, -135.05), (62.45, -114.37)):
        add("CA", lat, lon)
    return points


def case_fetch(country: str, lat: float, lon: float) -> list[dict]:
    """One CASE locator search.

    Uses curl.exe, like the other collectors, so HTTPS is verified against the Windows
    certificate store. Python's own TLS check rejects the certificate some company
    networks use to inspect traffic, which made every CASE search fail.
    """
    query = urllib.parse.urlencode(
        {
            "latitude": f"{lat:.5f}",
            "longitude": f"{lon:.5f}",
            "pageId": CASE_PAGE_ID,
            "language": "en-US",
            "country": country,
        }
    )
    curl = shutil.which("curl.exe") or shutil.which("curl")
    if not curl:
        raise RuntimeError("curl.exe is required to fetch CASE dealer data.")
    command = [curl, "--silent", "--show-error", "--location", "--compressed",
               "--max-time", "60", "--user-agent", CASE_USER_AGENT,
               "--header", "Accept: application/json",
               "--write-out", "\n%{http_code}", f"{CASE_URL}?{query}"]
    last_error = ""
    for attempt in range(3):
        try:
            result = subprocess.run(command, capture_output=True, timeout=70, text=True,
                                    encoding="utf-8", errors="replace")
        except subprocess.TimeoutExpired:
            last_error = "timeout"
        else:
            body, _, status = result.stdout.rpartition("\n")
            if result.returncode != 0:
                last_error = result.stderr.strip() or f"curl exited {result.returncode}"
            elif status == "404":  # no dealers / unsupported area
                return []
            elif status != "200":
                last_error = f"HTTP {status}"
            else:
                try:
                    results = json.loads(body).get("dealershipResults")
                except (ValueError, AttributeError) as error:
                    last_error = f"bad JSON: {error}"
                else:
                    if isinstance(results, list):
                        return results
                    last_error = "response had no dealershipResults list"
        time.sleep(2 * (attempt + 1))
    raise RuntimeError(last_error)


def _call_key(country: str, lat: float, lon: float) -> str:
    return f"{country}|{lat:.4f}|{lon:.4f}"


def _load_checkpoint() -> dict:
    if CASE_CHECKPOINT.exists():
        return json.loads(CASE_CHECKPOINT.read_text(encoding="utf-8"))
    return {"calls": {}, "dealers": {}}


def _save_checkpoint(state: dict) -> None:
    temporary = CASE_CHECKPOINT.with_suffix(".tmp")
    temporary.write_text(json.dumps(state), encoding="utf-8")
    temporary.replace(CASE_CHECKPOINT)


def case_sweep(fetch=case_fetch, workers: int = CASE_WORKERS, delay: float = CASE_DELAY) -> dict:
    """Adaptive grid sweep. Returns checkpoint state {'calls': {...}, 'dealers': {...}}."""
    state = _load_checkpoint()
    calls: dict = state["calls"]
    dealers: dict = state["dealers"]
    pending = [
        {"country": c, "lat": la, "lon": lo, "lat_sp": ls, "lon_sp": os_, "level": 0}
        for c, la, lo, ls, os_ in case_grid()
    ]
    while pending:
        todo = []
        children: list[dict] = []
        seen_keys: set[str] = set()
        for task in pending:
            key = _call_key(task["country"], task["lat"], task["lon"])
            if key in seen_keys:
                continue
            seen_keys.add(key)
            record = calls.get(key)
            if record is not None and record["status"] == "ok":
                children.extend(_children(task, record, calls))
            else:
                todo.append((key, task))

        def work(item):
            key, task = item
            try:
                results = fetch(task["country"], task["lat"], task["lon"])
                time.sleep(delay)
                return key, task, results, ""
            except Exception as error:  # noqa: BLE001
                return key, task, None, str(error)[:200]

        done = 0
        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = [pool.submit(work, item) for item in todo]
            for future in as_completed(futures):
                key, task, results, error = future.result()
                if results is None:
                    record = {**_task_fields(task), "result_count": 0, "at_cap": False,
                              "status": "error", "error": error, "new": 0, "subdivided": False}
                    calls[key] = record
                else:
                    new = 0
                    for item in results:
                        dealership = item.get("dealership") or {}
                        number = dealership.get("dealerNumber")
                        if number and number not in dealers:
                            dealers[number] = dealership
                            new += 1
                    at_cap = len(results) >= CASE_CAP
                    record = {**_task_fields(task), "result_count": len(results),
                              "at_cap": at_cap, "status": "ok", "error": "", "new": new,
                              "subdivided": False}
                    calls[key] = record
                    children.extend(_children(task, record, calls))
                done += 1
                if done % 20 == 0:
                    _save_checkpoint(state)
                    log(f"CASE level batch: {done}/{len(todo)} calls, {len(dealers)} dealers")
        _save_checkpoint(state)
        log(f"CASE batch finished: {len(todo)} calls, {len(dealers)} dealers, next {len(children)}")
        pending = children
    return state


def _task_fields(task: dict) -> dict:
    return {k: task[k] for k in ("country", "lat", "lon", "lat_sp", "lon_sp", "level")}


def _children(task: dict, record: dict, calls: dict) -> list[dict]:
    """Four offset sub-points when a call hit the cap and produced new dealers.

    Level-0 capped calls always subdivide; deeper calls subdivide only if they still
    revealed dealers not seen before (otherwise further splitting is not paying off).
    """
    if not record["at_cap"] or task["lat_sp"] / 2 < CASE_MIN_SPACING - 1e-9:
        return []
    if task["level"] > 0 and record.get("new", 0) == 0:
        return []
    record["subdivided"] = True
    out = []
    for dlat in (-1, 1):
        for dlon in (-1, 1):
            lat = round(task["lat"] + dlat * task["lat_sp"] / 4, 4)
            lon = round(task["lon"] + dlon * task["lon_sp"] / 4, 4)
            if _call_key(task["country"], lat, lon) in calls:
                continue
            out.append(
                {
                    "country": task["country"], "lat": lat, "lon": lon,
                    "lat_sp": task["lat_sp"] / 2, "lon_sp": task["lon_sp"] / 2,
                    "level": task["level"] + 1,
                }
            )
    return out


def case_rows(**kwargs) -> tuple[list[dict], list[dict], list[dict], dict]:
    """Return (rows, statuses, issues, meta)."""
    state = case_sweep(**kwargs)
    rows = []
    issues = []
    for number, dealership in state["dealers"].items():
        row = case_record_to_row(dealership)
        if row is None:
            issues.append(
                {
                    "manufacturer": "CASE",
                    "stage": "record_filter",
                    "search_seed": number,
                    "error": f"excluded {dealership.get('dealerName')} "
                    f"({dealership.get('countryCode')}/{dealership.get('shippingStateProv')})",
                }
            )
            continue
        rows.append(row)
    unique = deduplicate(rows)
    statuses = [
        {
            "lat": r["lat"], "lon": r["lon"], "country": r["country"],
            "result_count": r["result_count"], "at_cap": r["at_cap"],
            "status": r["status"], "error": r["error"],
            "level": r["level"], "spacing_deg": r["lat_sp"], "subdivided": r["subdivided"],
        }
        for r in state["calls"].values()
    ]
    ok = [s for s in statuses if s["status"] == "ok"]
    meta = {
        "calls": len(statuses),
        "errors": sum(s["status"] != "ok" for s in statuses),
        "capped_calls": sum(bool(s["at_cap"]) for s in ok),
        "capped_not_subdivided": sum(bool(s["at_cap"]) and not s["subdivided"] for s in ok),
        "capped_at_finest": sum(
            bool(s["at_cap"]) and s["spacing_deg"] / 2 < CASE_MIN_SPACING - 1e-9 for s in ok
        ),
        "dealer_numbers": len(state["dealers"]),
    }
    # Never hand back an empty or mostly-failed sweep as if it were real data:
    # it would replace the CASE dealers in the workbook with almost nothing.
    if meta["calls"] and (not unique or meta["errors"] > 0.25 * meta["calls"]):
        sample = next((s["error"] for s in statuses if s["error"]), "")
        raise RuntimeError(
            f"CASE sweep looks broken: {meta['errors']} of {meta['calls']} searches failed, "
            f"{len(unique)} dealers found. First error: {sample[:200]}"
        )
    return unique, statuses, issues, meta


# --------------------------------------------------------------------------
# Workbook
# --------------------------------------------------------------------------
def read_notes(workbook_path: Path) -> list[dict]:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    sheet = workbook["NA CE Collection Notes"]
    iterator = sheet.iter_rows(values_only=True)
    headers = next(iterator)
    notes = [dict(zip(headers, values)) for values in iterator if any(values)]
    workbook.close()
    return notes


def build_notes(existing: list[dict], counts: dict, country_counts: dict, meta: dict) -> list[dict]:
    yanmar_meta = meta.get("yanmar", {})
    case_meta = meta.get("case", {})
    source_text = (
        "live in-browser refresh succeeded"
        if yanmar_meta.get("source") == "live"
        else "saved raw JSON from an earlier in-browser fetch was used"
        + (f" (live refresh failed: {yanmar_meta.get('fallback_reason')})"
           if yanmar_meta.get("fallback_reason") else "")
    )
    yanmar = {
        "Manufacturer": "Yanmar",
        "Locations": counts["Yanmar"],
        "Collection Status": "Collected",
        "Coverage / Limitation": (
            "Yanmar compact equipment dealer feed (category 5000) for US, Canada and Mexico, "
            "fetched with in-page fetch() inside a browser session because direct requests "
            f"return HTTP 403; {source_text}. Countries: "
            + ", ".join(f"{k} {v}" for k, v in country_counts["Yanmar"].items())
            + ". Feed covers compact equipment dealers only, not the full Yanmar network "
            "(no agriculture/marine/engine channels). A few records carried the street in "
            "the title field and no business name; those use the website domain as the "
            "dealer name. Products are intentionally blank; county is blank."
        ),
        "Official Locator": YANMAR_LOCATOR,
    }
    case = {
        "Manufacturer": "CASE",
        "Locations": counts["CASE"],
        "Collection Status": "Geographic search collection",
        "Coverage / Limitation": (
            "Official dealer locator API (get-dealer-by-geo-code), which returns at most 20 "
            "dealers within about 200 miles per call. Collected with a grid sweep over the US "
            "and southern Canada (plus Alaska, Hawaii, Whitehorse, Yellowknife), subdividing "
            f"wherever a call hit the cap; {case_meta.get('calls', 0)} API calls, "
            f"{case_meta.get('capped_calls', 0)} hit the 20-result cap, "
            f"{case_meta.get('capped_not_subdivided', 0)} capped calls were not subdivided "
            "(finest spacing reached or no new dealers found), "
            f"{case_meta.get('errors', 0)} calls failed. Countries: "
            + ", ".join(f"{k} {v}" for k, v in country_counts["CASE"].items())
            + ". The CASE locator offers United States, Canada and Puerto Rico only; Mexico "
            "is not offered and Puerto Rico is out of scope here. Results are not a "
            "guaranteed census. Products are intentionally blank; county is blank."
        ),
        "Official Locator": CASE_LOCATOR,
    }
    replacements = {"Yanmar": yanmar, "CASE": case}
    notes = [replacements.pop(str(r["Manufacturer"]), r) for r in existing]
    notes.extend(replacements.values())
    return notes


def check_not_locked(path: Path) -> None:
    lock = path.with_name(f"~${path.name}")
    if lock.exists():
        raise RuntimeError(f"Lock file present, workbook is open elsewhere: {lock}")
    try:
        with path.open("ab"):
            pass
    except PermissionError as error:
        raise RuntimeError(f"Workbook is locked: {path}") from error


def read_csv_rows(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig", newline="") as handle:
        rows = []
        for record in csv.DictReader(handle):
            row = {column: record.get(column, "") for column in MAIN_COLUMNS}
            for column in ("Latitude", "Longitude"):
                row[column] = float(row[column]) if row[column] not in ("", None) else None
            rows.append(row)
    return rows


def update_workbook(workbook_path: Path, output_dir: Path) -> dict:
    check_not_locked(workbook_path)
    meta = json.loads(META_FILE.read_text(encoding="utf-8"))
    additions = {
        "Yanmar": read_csv_rows(output_dir / "yanmar.csv"),
        "CASE": read_csv_rows(output_dir / "case.csv"),
    }
    counts = {name: len(rows) for name, rows in additions.items()}
    country_counts = {
        name: {c: sum(r["Country"] == c for r in rows) for c in sorted({r["Country"] for r in rows})}
        for name, rows in additions.items()
    }
    notes = build_notes(read_notes(workbook_path), counts, country_counts, meta)
    saved, backup = save_workbook(workbook_path, additions, notes)
    if saved != workbook_path:
        if saved.exists():
            saved.unlink()
        raise RuntimeError(f"Workbook was locked during save; fallback copy removed: {saved}")
    return {"workbook": str(saved), "backup": str(backup), "counts": counts,
            "country_counts": country_counts}


def collect(output_dir: Path, live_yanmar: bool) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    meta: dict = {}
    issues: list[dict] = []

    yanmar, yanmar_issues, meta["yanmar"] = yanmar_rows(live=live_yanmar)
    issues.extend(yanmar_issues)
    write_csv(output_dir / "yanmar.csv", yanmar, MAIN_COLUMNS)
    log(f"Yanmar: {len(yanmar)} rows ({meta['yanmar']['source']})")

    case, statuses, case_issues, meta["case"] = case_rows()
    issues.extend(case_issues)
    write_csv(output_dir / "case.csv", case, MAIN_COLUMNS)
    write_csv(
        output_dir / "case_search_status.csv",
        statuses,
        ["lat", "lon", "country", "result_count", "at_cap", "status", "error",
         "level", "spacing_deg", "subdivided"],
    )
    write_csv(
        output_dir / "yanmar_case_issues.csv",
        issues,
        ["manufacturer", "stage", "search_seed", "error"],
    )
    META_FILE.write_text(json.dumps(meta, indent=2), encoding="utf-8")
    log(f"CASE: {len(case)} rows; meta {meta['case']}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=WORKBOOK)
    parser.add_argument("--output-dir", type=Path, default=OUTPUT_DIR)
    parser.add_argument("--no-live-yanmar", action="store_true")
    parser.add_argument("--skip-workbook", action="store_true")
    parser.add_argument("--workbook-only", action="store_true")
    args = parser.parse_args()
    if not args.workbook_only:
        collect(args.output_dir, live_yanmar=not args.no_live_yanmar)
    if not args.skip_workbook:
        result = update_workbook(args.workbook, args.output_dir)
        log("Workbook updated: " + json.dumps(result))
        print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
