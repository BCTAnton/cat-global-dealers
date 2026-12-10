"""Fill blank County cells from latitude/longitude using offline boundary files.

US: Census county boundaries. Canada: census divisions. Mexico: municipios.
Only blank County cells are filled; no other column is changed.

Usage:
    python fill_counties.py --dry-run      # compute and log, do not write
    python fill_counties.py                # compute, back up, and update the workbook
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import os
import shutil
import sys
import tempfile
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path

import subprocess

import shapefile  # pyshp
from openpyxl import load_workbook
from shapely import STRtree
from shapely.geometry import Point, mapping, shape
from shapely.ops import nearest_points
from shapely.validation import make_valid

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
CACHE = ROOT / "boundaries_cache"
BACKUP_DIR = ROOT / "archive" / "previous_workbooks"
LOG_CSV = ROOT / "county_fill_log.csv"
UA = {"User-Agent": "DealerLocationsCollector/1.0"}

US_URL = "https://www2.census.gov/geo/tiger/GENZ2023/shp/cb_2023_us_county_500k.zip"
GEOBOUNDARIES_API = "https://www.geoboundaries.org/api/current/gbOpen/{iso}/ADM2/"
# Statistics Canada 2021 census divisions, cartographic boundary file (EPSG:3347, field CDNAME).
# The zip on www12.statcan.gc.ca can sit behind a Cloudflare browser check (HTTP 403 for curl);
# the same 2021 CD layer is then read from Statistics Canada's ArcGIS REST service in lon/lat.
CAN_CD_ZIP_URL = ("https://www12.statcan.gc.ca/census-recensement/2021/geo/sip-pis/"
                  "boundary-limites/files-fichiers/lcd_000b21a_e.zip")
CAN_CD_REST_URL = ("https://geo.statcan.gc.ca/geo_wa/rest/services/2021/"
                   "Cartographic_boundary_files/MapServer/4/query")
CAN_CD_EXPECTED = 293
CAN_CD_CACHE = CACHE / "CAN_cd_2021.geojson"
CANADA_SOURCE = ""  # set by load_canada(): the zip URL or the REST URL the cache came from
CAN_PROVINCES = {
    "10": "Newfoundland and Labrador", "11": "Prince Edward Island", "12": "Nova Scotia",
    "13": "New Brunswick", "24": "Quebec", "35": "Ontario", "46": "Manitoba",
    "47": "Saskatchewan", "48": "Alberta", "59": "British Columbia", "60": "Yukon",
    "61": "Northwest Territories", "62": "Nunavut",
}
CAN_PROVINCE_ALIASES = {
    **{name.casefold(): name for name in CAN_PROVINCES.values()},
    "yukon territory": "Yukon", "québec": "Quebec",
    "ab": "Alberta", "bc": "British Columbia", "mb": "Manitoba", "nb": "New Brunswick",
    "nl": "Newfoundland and Labrador", "ns": "Nova Scotia", "nt": "Northwest Territories",
    "nu": "Nunavut", "on": "Ontario", "pe": "Prince Edward Island", "pei": "Prince Edward Island",
    "qc": "Quebec", "sk": "Saskatchewan", "yt": "Yukon",
}
NEAREST_LIMIT_M = 2000.0
EARTH_RADIUS_M = 6_371_008.8


class Layer:
    """A set of polygons with names and an optional state name for sanity checks."""

    def __init__(self, geometries: list, names: list[str], states: list[str] | None = None):
        self.geometries = geometries
        self.names = names
        self.states = states or [""] * len(names)
        self.tree = STRtree(geometries)

    def lookup(self, lat: float, lon: float) -> tuple[str, str, str, float]:
        """Return (name, state, method, distance_m). Method: inside / nearest / none."""
        point = Point(lon, lat)
        hits = self.tree.query(point, predicate="intersects")
        if len(hits):
            index = int(hits[0])
            return self.names[index], self.states[index], "inside", 0.0
        index, metres = self.nearest(lat, lon)
        if metres <= NEAREST_LIMIT_M:
            return self.names[index], self.states[index], "nearest", metres
        return "", "", "none", metres

    def nearest(self, lat: float, lon: float) -> tuple[int, float]:
        """Index of the nearest polygon and the great-circle distance to its edge in metres."""
        point = Point(lon, lat)
        index = int(self.tree.nearest(point))
        edge, _ = nearest_points(self.geometries[index], point)
        return index, haversine_m(lat, lon, edge.y, edge.x)


def haversine_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = p2 - p1, math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * EARTH_RADIUS_M * math.asin(min(1.0, math.sqrt(a)))


def download(url: str, target: Path) -> Path:
    """Download with curl.exe, which uses the Windows certificate store."""
    if target.exists() and target.stat().st_size > 0:
        return target
    CACHE.mkdir(parents=True, exist_ok=True)
    partial = target.with_suffix(target.suffix + ".part")
    result = subprocess.run(
        ["curl.exe", "-L", "-sS", "--fail", "--max-time", "600",
         "-A", UA["User-Agent"], "-o", str(partial), url],
        capture_output=True, text=True,
    )
    if result.returncode != 0 or not partial.exists() or partial.stat().st_size == 0:
        partial.unlink(missing_ok=True)
        raise RuntimeError(f"Download failed for {url}: {result.stderr.strip()}")
    partial.replace(target)
    return target


def load_us() -> Layer:
    archive = download(US_URL, CACHE / "us_county.zip")
    folder = CACHE / "us_county"
    if not folder.exists():
        with zipfile.ZipFile(archive) as zf:
            zf.extractall(folder)
    shp = next(folder.glob("*.shp"))
    reader = shapefile.Reader(str(shp))
    fields = [f[0] for f in reader.fields[1:]]
    geometries, names, states = [], [], []
    for sr in reader.iterShapeRecords():
        rec = dict(zip(fields, sr.record))
        geometries.append(shape(sr.shape.__geo_interface__))
        names.append(str(rec.get("NAMELSAD") or rec.get("NAME") or ""))
        states.append(str(rec.get("STATE_NAME") or ""))
    return Layer(geometries, names, states)


def load_geoboundaries(iso: str) -> Layer:
    meta_path = download(GEOBOUNDARIES_API.format(iso=iso), CACHE / f"{iso}_meta.json")
    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    url = meta.get("simplifiedGeometryGeoJSON") or meta.get("gjDownloadURL")
    data_path = download(url, CACHE / f"{iso}_adm2.geojson")
    collection = json.loads(data_path.read_text(encoding="utf-8"))
    geometries, names = [], []
    for feature in collection["features"]:
        props = feature.get("properties") or {}
        name = props.get("shapeName") or props.get("NAME") or ""
        geom = shape(feature["geometry"])
        if not geom.is_valid:
            geom = geom.buffer(0)
        geometries.append(geom)
        names.append(str(name))
    return Layer(geometries, names)


def _canada_from_zip() -> list[dict]:
    """Read the StatCan CD shapefile (EPSG:3347) and reproject it to lon/lat."""
    from pyproj import Transformer
    from shapely.ops import transform

    archive = download(CAN_CD_ZIP_URL, CACHE / "lcd_000b21a_e.zip")
    folder = CACHE / "can_cd_2021"
    if not folder.exists():
        with zipfile.ZipFile(archive) as zf:
            zf.extractall(folder)
    shp = next(folder.rglob("*.shp"))
    cpg = shp.with_suffix(".cpg")
    encoding = cpg.read_text().strip() if cpg.exists() else "utf-8"
    project = Transformer.from_crs("EPSG:3347", "EPSG:4326", always_xy=True).transform
    reader = shapefile.Reader(str(shp), encoding=encoding)
    fields = [f[0] for f in reader.fields[1:]]
    features = []
    for sr in reader.iterShapeRecords():
        rec = dict(zip(fields, sr.record))
        geom = transform(project, shape(sr.shape.__geo_interface__))
        features.append({"type": "Feature", "geometry": mapping(geom),
                         "properties": {"CDUID": rec["CDUID"], "CDNAME": rec["CDNAME"], "PRUID": rec["PRUID"]}})
    return features


def _rest_json(query: str, name: str) -> dict:
    path = CACHE / f"_can_cd_{name}.json"
    download(CAN_CD_REST_URL + query, path)
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    finally:
        path.unlink(missing_ok=True)
    if "error" in data:
        raise RuntimeError(f"StatCan REST error: {str(data['error'])[:300]}")
    return data


def _canada_from_rest(batch: int = 10) -> list[dict]:
    """Fetch StatCan's ArcGIS REST CD layer in object-id batches, as lon/lat GeoJSON.

    Full-precision geometry is several MB per division, so the server is asked for
    6-decimal coordinates generalised to 0.00005 degrees (about 5 m).
    """
    def fetch(object_ids: list[int], offset: float) -> list[dict]:
        chunk = ",".join(str(i) for i in object_ids)
        query = (f"?objectIds={chunk}&outFields=CDUID,CDNAME,PRUID&outSR=4326&f=geojson"
                 f"&geometryPrecision=6&maxAllowableOffset={offset:.5f}")
        return _rest_json(query, f"batch_{object_ids[0]}")["features"]

    ids = sorted(_rest_json("?where=1%3D1&returnIdsOnly=true&f=json", "ids")["objectIds"])
    features: list[dict] = []
    for start in range(0, len(ids), batch):
        chunk_ids = ids[start:start + batch]
        try:
            features.extend(fetch(chunk_ids, 0.00005))
            continue
        except RuntimeError as exc:
            print(f"Canada batch {chunk_ids[0]}-{chunk_ids[-1]} failed ({exc}); retrying one by one", flush=True)
        for object_id in chunk_ids:
            # Very large Arctic divisions can make the server fail; coarser generalisation there is harmless.
            for offset in (0.00005, 0.0002, 0.001):
                try:
                    features.extend(fetch([object_id], offset))
                    if offset != 0.00005:
                        print(f"Canada object {object_id} fetched with maxAllowableOffset={offset}", flush=True)
                    break
                except RuntimeError:
                    continue
            else:
                raise RuntimeError(f"Could not fetch census division object {object_id}")
    return features


def load_canada() -> Layer:
    """Statistics Canada 2021 census divisions (CDNAME), cached as lon/lat GeoJSON."""
    if not CAN_CD_CACHE.exists():
        try:
            features, source = _canada_from_zip(), CAN_CD_ZIP_URL
        except Exception as exc:  # zip blocked or unreadable: use the REST copy of the same layer
            print(f"Canada zip unavailable ({exc}); using StatCan REST service", flush=True)
            features, source = _canada_from_rest(), CAN_CD_REST_URL
        if len(features) != CAN_CD_EXPECTED:
            raise RuntimeError(f"Expected {CAN_CD_EXPECTED} census divisions, got {len(features)}")
        # Repair generalised rings once, here, so later runs can skip the slow validity checks.
        for feature in features:
            geom = shape(feature["geometry"])
            if not geom.is_valid:
                feature["geometry"] = mapping(make_valid(geom))
        CACHE.mkdir(parents=True, exist_ok=True)
        tmp = CAN_CD_CACHE.with_suffix(".part")
        tmp.write_text(json.dumps({"type": "FeatureCollection", "source": source, "geometry_valid": True,
                                   "features": features}), encoding="utf-8")
        tmp.replace(CAN_CD_CACHE)
    collection = json.loads(CAN_CD_CACHE.read_text(encoding="utf-8"))
    global CANADA_SOURCE
    CANADA_SOURCE = collection.get("source", "")
    checked = bool(collection.get("geometry_valid"))
    geometries, names, states = [], [], []
    for feature in collection["features"]:
        props = feature["properties"]
        geom = shape(feature["geometry"])
        if not checked and not geom.is_valid:
            geom = make_valid(geom)
        geometries.append(geom)
        names.append(" ".join(str(props["CDNAME"]).split()))  # StatCan pads "Division No.  1"
        states.append(CAN_PROVINCES.get(str(props["PRUID"]), ""))
    return Layer(geometries, names, states)


def to_float(value: object) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def norm(text: object) -> str:
    return str(text or "").strip().casefold()


def process_sheet(sheet, layers: dict[str, Layer], log: list[dict], cache: dict) -> int:
    headers = [c.value for c in sheet[1]]
    col = {name: i for i, name in enumerate(headers)}
    for required in ("County", "Latitude", "Longitude", "Country", "State/Province"):
        if required not in col:
            raise ValueError(f"{sheet.title}: missing column {required}")
    filled = 0
    for row in sheet.iter_rows(min_row=2):
        county_cell = row[col["County"]]
        if str(county_cell.value or "").strip():
            continue
        lat = to_float(row[col["Latitude"]].value)
        lon = to_float(row[col["Longitude"]].value)
        country = str(row[col["Country"]].value or "").strip()
        state = str(row[col["State/Province"]].value or "").strip()
        layer = layers.get(country)
        entry = {
            "sheet": sheet.title,
            "row": row[0].row,
            "manufacturer": row[col["Manufacturer"]].value if "Manufacturer" in col else "",
            "dealer": row[col["Dealer Name"]].value if "Dealer Name" in col else "",
            "country": country,
            "state": state,
            "lat": lat,
            "lon": lon,
            "county_filled": "",
            "method": "none",
            "distance_m": "",
            "mismatch_flag": "",
            "Coordinate Check": "",
        }
        if layer is None or lat is None or lon is None:
            log.append(entry)
            continue
        key = (country, round(lat, 5), round(lon, 5))
        if key not in cache:
            cache[key] = layer.lookup(lat, lon)
        name, boundary_state, method, metres = cache[key]
        entry["method"] = method
        entry["distance_m"] = round(metres, 1)
        if name:
            entry["county_filled"] = name
            county_cell.value = name
            filled += 1
            if country == "Canada":
                # Canadian State/Province cells are messy ("Chambly, Qc", blank); only compare recognised names.
                row_state = CAN_PROVINCE_ALIASES.get(norm(state).replace(".", ""), "")
            else:
                row_state = state
            if (country in ("United States", "Canada") and boundary_state and row_state
                    and norm(boundary_state) != norm(row_state)):
                entry["mismatch_flag"] = f"boundary state {boundary_state}"
                entry["Coordinate Check"] = (
                    f"CHECK: coordinates fall in {boundary_state}, row State/Province is {state}; "
                    "county filled from coordinates")
        log.append(entry)
    return filled


def blank_counts(workbook) -> Counter:
    counts: Counter = Counter()
    sheet = workbook["All Dealers"]
    headers = [c.value for c in sheet[1]]
    ci, co, mi = headers.index("County"), headers.index("Country"), headers.index("Manufacturer")
    for values in sheet.iter_rows(min_row=2, values_only=True):
        counts["total"] += 1
        if not str(values[ci] or "").strip():
            counts["blank"] += 1
            counts[f"blank country {values[co]}"] += 1
            counts[f"blank mfr {values[mi]}"] += 1
    return counts


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--workbook", default=str(WORKBOOK))
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    path = Path(args.workbook)

    layers = {
        "United States": load_us(),
        "Canada": load_canada(),
        "Mexico": load_geoboundaries("MEX"),
    }
    print({name: len(layer.names) for name, layer in layers.items()}, flush=True)

    workbook = load_workbook(path)
    before = blank_counts(workbook)
    log: list[dict] = []
    cache: dict = {}
    skip = {"Locator Overlap", "NA CE Collection Notes", "Ground Maint Collection Notes",
            "County Method"}
    filled_by_sheet = {}
    for sheet in workbook.worksheets:
        if sheet.title in skip or "County" not in [c.value for c in sheet[1]]:
            continue
        filled_by_sheet[sheet.title] = process_sheet(sheet, layers, log, cache)
    after = blank_counts(workbook)

    fields = list(log[0].keys()) if log else []
    with LOG_CSV.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(log)

    methods = Counter(e["method"] for e in log if e["sheet"] == "All Dealers")
    mismatches = [e for e in log if e["mismatch_flag"] and e["sheet"] == "All Dealers"]
    print("before", dict(before))
    print("after", dict(after))
    print("methods (All Dealers)", dict(methods))
    print("filled by sheet", filled_by_sheet)
    print("state/province mismatches (All Dealers)", len(mismatches),
          dict(Counter(e["country"] for e in mismatches)))
    for e in mismatches:
        print("  ", e["row"], e["manufacturer"], e["dealer"], "|", e["state"], "|", e["mismatch_flag"],
              "|", e["county_filled"], e["lat"], e["lon"])
    unresolved = [e for e in log if e["method"] == "none" and e["sheet"] == "All Dealers"]
    print("left blank (All Dealers)", len(unresolved))
    for e in unresolved:
        print("  ", e["row"], e["manufacturer"], e["dealer"], "|", e["state"], e["country"], "|",
              e["lat"], e["lon"], "| nearest polygon m", e["distance_m"])
    samples = [e["county_filled"] for e in log if e["county_filled"]][:8]
    print("sample values", samples, flush=True)

    if args.dry_run:
        print("dry run: workbook not written")
        return 0

    lock = path.parent / f"~${path.name}"
    if lock.exists():
        print(f"LOCKED: {lock} exists; close the workbook in Excel and rerun. Nothing written.")
        return 2
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup = BACKUP_DIR / f"{path.stem}_before_counties_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    handle, tmp_name = tempfile.mkstemp(prefix=f".{path.stem}_", suffix=".tmp.xlsx", dir=path.parent)
    os.close(handle)
    tmp = Path(tmp_name)
    try:
        notes = workbook["NA CE Collection Notes"] if "NA CE Collection Notes" in workbook.sheetnames else None
        if "County Method" in workbook.sheetnames:
            workbook.remove(workbook["County Method"])
        method_sheet = workbook.create_sheet("County Method")
        method_sheet.append(["Item", "Detail"])
        method_sheet.append(["Method", "Offline point-in-polygon lookup of each dealer's latitude/longitude. Only blank County cells were filled."])
        method_sheet.append(["United States", "US Census 2023 cartographic county boundaries (county legal name)."])
        if CANADA_SOURCE == CAN_CD_REST_URL:
            canada_text = ("Statistics Canada 2021 Census divisions, cartographic boundary layer lcd_000b21s_e "
                           "(293 divisions, CDNAME), the Canadian county equivalent. Read from Statistics Canada's "
                           "ArcGIS REST service (geo.statcan.gc.ca) reprojected from EPSG:3347 to lon/lat, "
                           "generalised to about 5 m.")
        else:
            canada_text = ("Statistics Canada 2021 Census divisions, cartographic boundary file lcd_000b21a_e "
                           "(293 divisions, CDNAME), the Canadian county equivalent; reprojected from EPSG:3347 "
                           "to lon/lat.")
        method_sheet.append(["Canada", canada_text])
        method_sheet.append(["Mexico", "geoBoundaries ADM2 (municipios), the Mexican county equivalent."])
        method_sheet.append(["Offshore points", f"Points outside every polygon take the nearest polygon within {int(NEAREST_LIMIT_M)} m; otherwise left blank."])
        method_sheet.append(["Log", "county_fill_log.csv lists every row that was filled or could not be filled. "
                             "Its Coordinate Check column flags rows whose coordinates fall in a different "
                             "US state or Canadian province than the row's State/Province; their County was "
                             "filled from the coordinates and no other column was changed."])
        method_sheet.column_dimensions["A"].width = 18
        method_sheet.column_dimensions["B"].width = 110
        workbook.save(tmp)
        workbook.close()
        check = load_workbook(tmp, read_only=True, data_only=True)
        orig = load_workbook(path, read_only=True, data_only=True)
        for title in orig.sheetnames:
            if title in skip:
                continue
            a = list(orig[title].iter_rows(values_only=True))
            b = list(check[title].iter_rows(values_only=True))
            if len(a) != len(b):
                raise ValueError(f"{title}: row count changed")
            h = list(a[0])
            if "County" not in h:
                continue
            ci = h.index("County")
            for ra, rb in zip(a, b):
                for i, (x, y) in enumerate(zip(ra, rb)):
                    if i == ci:
                        if str(x or "").strip() and x != y:
                            raise ValueError(f"{title}: existing county changed")
                    elif x != y:
                        raise ValueError(f"{title}: non-county cell changed")
        check.close()
        orig.close()
        shutil.copy2(path, backup)
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            tmp.unlink()
    print("updated", path, "backup", backup)
    return 0


if __name__ == "__main__":
    import traceback

    run_log = open(ROOT / "county_fill_run.log", "w", encoding="utf-8", buffering=1)
    sys.stdout = run_log
    sys.stderr = run_log
    try:
        code = main()
    except Exception:
        traceback.print_exc()
        code = 1
    print(f"EXIT {code}")
    run_log.close()
    sys.exit(code)
