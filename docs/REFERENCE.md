# Dealer Intelligence Pilot: detailed reference

> **Read `README.md` first.** This file is the original detailed project notes.
> The method descriptions are still accurate. Some file names are out of date:
> every collector now writes to `Dealer_Locations_core_oems_NA_expanded.xlsx`.
> `Dealer_Locations_core_oems.xlsx` and `Dealer_Locations_revised.xlsx` are
> retired, and Linde is not in the main workbook. The location counts below are
> from the first collection. All brands were refreshed on 11 December 2026 with
> `refresh.py`, and the README has the current totals. Where this file and the
> README disagree, the README is correct.

This repository contains OEM dealer-locator collectors and an
evidence-aware normalization pilot. `Dealer_Locations_core_oems.xlsx` is the
selected working dealer workbook. The separate product-normalization and
intelligence pilots use their own documented inputs and outputs; neither
verifies a live census of dealers.

## Start here

- **Main dealer-locations workbook:** `Dealer_Locations_core_oems.xlsx`
  (the four core brands plus North American construction-equipment additions;
  separate tabs preserve dealer rows, locator overlaps, and collection limitations).
- **Current product-normalization input:** `Dealer_Locations_brand_research_complete.xlsx`.
- **Current normalized output:** `Dealer_Brand_Research_Normalized.xlsx`
  (built only from the product-normalization input; Bobcat is not included because
  that workbook has no Bobcat dealer rows).
- **New Linde/Toro locator pilot:** `additional_manufacturer_pilot_output\Additional_Manufacturer_Locator_Pilot.xlsx`.
- **Most recent dealer and brand evidence input:** `Dealer_Locations_brand_research_complete.xlsx`.
- **Pilot database, CSV exports, and validation report:** `dealer_intelligence_pilot_final\`.
- **Current pipeline and tests:** `dealer_intelligence.py` and `tests\`.
- **Earlier intermediate workbook versions:** `archive\previous_workbooks\`.
- **Older generated workbooks:** `archive\generated_workbooks\`.

## Run the pilot

From the repository root in PowerShell:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
.\.venv\Scripts\python.exe .\dealer_intelligence.py
```

By default, the script reads the existing workbook and Cat HTML table export,
then writes to `dealer_intelligence_output\`. Use a new output directory to
preserve earlier results:

```powershell
.\.venv\Scripts\python.exe .\dealer_intelligence.py `
  --output-dir .\dealer_intelligence_pilot_output `
  --pilot-size-per-manufacturer 15
```

The default pilot is 15 source records per core OEM (Caterpillar, Kubota, and
John Deere). `pilot_validation_report.md` reports data coverage and limitations;
it does not claim independent website accuracy.

## Normalize the dealer brand-research workbook

Run the dataset refresh from PowerShell:

```powershell
.\.venv\Scripts\python.exe .\normalize_dealer_products.py
```

The script reads only `Dealer_Locations_brand_research_complete.xlsx`, filters
to its core manufacturer rows (Caterpillar, Kubota, and John Deere), preserves
the source workbook columns, and normalizes its `Products` values. It does not
read `data.xlsx` or merge records from `Dealer_Locations_revised.xlsx`. Bobcat
is therefore not included in this output until a Bobcat source is deliberately
added. The script writes `Dealer_Brand_Research_Normalized.xlsx` and does not
modify its input. If the output already exists, use
`--overwrite` explicitly to rebuild it:

```powershell
.\.venv\Scripts\python.exe .\normalize_dealer_products.py --overwrite
```

The output keeps the `All Dealers` column layout and adds `Product Mapping`,
`Unmatched Products`, `Category Statistics`, and `Update Summary` sheets.
Products are split on commas/semicolons, normalized to the configured
categories, and emitted as semicolon-separated values. Exact aliases and clear
keyword/range matches are applied first; fuzzy matches require a high,
unambiguous score. Anything uncertain remains blank in the normalized
`Products` cell and appears in `Unmatched Products` for review. The mapping
sheet records the original label, normalized category, method, confidence,
count, and source dataset.

The normalized workbook is based on the saved brand-research source, not a
live dealer-locator refresh. Source labels such as `CTL`, `SSL`, and `ZT` are
handled through the explicit normalization step.

## What is included

- `schema.sql`: normalized SQLite tables for dealerships, dealer groups,
  manufacturers, equipment categories, source records, relationships, and
  traceable evidence.
- `config\equipment_taxonomy.json`: 19 standardized equipment categories,
  aliases, manufacturer-specific exact terms, exclusions, and ambiguous
  terms. Broad locator labels such as `Machines`, `Agriculture`, and
  `Compact Construction Equipment` are not expanded into specific equipment.
- `normalize_dealer_products.py`: normalizes product labels from
  `Dealer_Locations_brand_research_complete.xlsx` and produces the normalized
  workbook and product review sheets without changing the source workbook.
- `config\manufacturer_registry.json`: the core OEMs plus candidate
  manufacturers, explicitly marked unverified unless supported by evidence.
- `config\oem_adapters.json`: notes on the locator endpoints and response
  fields identified for the existing OEM collectors. This is documentation;
  the pilot does not make live API requests.
- `collect_linde_toro_locations.py`: collects Linde's official North American
  locator JSON and runs a rate-limited Toro local-search pilot around the
  distinct Linde dealer postal codes. This is separate from the existing
  normalized-data pilot and does not overwrite its workbook or inputs.
- `collect_bobcat_agco_jcb.py`: paginates Bobcat's public dealer locator. It
  updates `Dealer_Locations_revised.xlsx` after saving a pre-update backup.
- `collect_na_ce_locations.py`: collects available official Wacker Neuson,
  Kobelco, Hitachi, Hyundai CE, and DEVELON locator records and updates the
  selected core workbook after saving a backup.
- `dealer_intelligence.py`: imports the current workbook and enriches matched
  Cat records with original locator identifiers and branch websites from the
  HTML-encoded legacy `.xls` file.

## Additional manufacturer locator pilot

### North American construction-equipment dealers

Run the collector from PowerShell:

```powershell
.\.venv\Scripts\python.exe .\collect_na_ce_locations.py
```

It reads the locator APIs for Wacker Neuson, Kobelco, Hitachi, Hyundai
Construction Equipment, and DEVELON; deduplicates dealer locations per brand;
and appends the rows to `Dealer_Locations_core_oems.xlsx` and brand sheets.
It preserves the 12 existing columns, leaves Products blank as requested, and
uses the source coordinates or a rate-limited ArcGIS fallback if coordinates
are missing. County remains blank when the manufacturer source does not return
it. Wacker's locator feed includes category-unknown and non-dealer location
types, which are retained for coverage and disclosed in the notes sheet. The
workbook gets an `NA CE Collection Notes` sheet, and a pre-update copy is saved
under `archive\previous_workbooks\`. CSVs, search-status logs, and collection
issues go to `na_ce_locations_output\`.
If Excel has the source workbook open and prevents replacement, the collector
keeps it untouched and writes `Dealer_Locations_core_oems_NA_expanded.xlsx`.

Hyundai CE and DEVELON use radius/nearby searches, not full network exports, so
their results are best-effort geographic collections. DEVELON searches that
return 10 records receive one local refinement pass, but coverage can still be
incomplete. The collection-notes sheet records these limitations.

Yanmar and CASE are collected by `collect_yanmar_case.py` and added to
`Dealer_Locations_core_oems_NA_expanded.xlsx` (`--workbook-only` rebuilds the
workbook update from the saved CSVs). Yanmar's locator `dealers.json` feed
(compact equipment, category 5000) returns HTTP 403 to direct requests, so it is
fetched with an in-browser `fetch()` from the locator page: 256 locations
(United States 231, Canada 24, Mexico 1). CASE uses a grid sweep of the public
`get-dealer-by-geo-code` endpoint, which returns at most 20 dealers within
roughly 200 miles per search; capped searches are subdivided. CASE covers the
United States and Canada only: 354 locations (United States 308, Canada 46).
The CASE result is a geographic collection, not a guaranteed census.

Products are intentionally not populated. County is only populated when the
manufacturer response supplies it. Existing core rows are retained unchanged.

The Linde/Toro pilot can be rerun from PowerShell:

```powershell
.\.venv\Scripts\python.exe .\collect_linde_toro_locations.py
```

It uses `curl.exe` with normal TLS verification to retrieve Linde's public JSON
feed and Toro's public locator result pages. Toro searches are separated by a
minimum 0.25-second delay (0.35 seconds by default), use the Homeowner / Lawn
Mowers locator category, and search within 25 miles of each distinct postal
code in Linde's US, Canadian, and Mexican dealer list. Its results are therefore
a geographically seeded pilot, not a census of Toro dealers. Toro's locator
does not expose county in the result payload. `--skip-toro` collects only the
complete Linde North American feed; `--delay-seconds` can increase the delay.

The output folder includes separate Linde, Toro, and current core-OEM CSVs, an
observed-overlap table, Toro search seeds, failures, a summary, and an Excel
workbook with the same review tables. Exact address and close-coordinate
matches are distinguished from nearby candidates; neither proves ownership or
that a dealer sells every listed manufacturer's products at that branch.
Toro products in the export identify the locator search category, not an
independently verified inventory claim.

The latest Linde/Toro pilot has also been added to
`Dealer_Locations_revised.xlsx`: its `All Dealers` tab includes the new
locations, and additional tabs retain Linde/Toro source fields, locator overlap
candidates, collection status, and search failures. Rerunning this collector
refreshes its separate output folder; it does not automatically update the
main workbook.

### Ground-maintenance dealers (Kioti, TYM, LS Tractor, Toro, Bad Boy, Polaris, Ariens, Gravely)

Run the collector from PowerShell:

```powershell
.\.venv\Scripts\python.exe .\collect_ground_maintenance.py
```

It collects each manufacturer's official public dealer locator, writes one CSV
per brand to `ground_maintenance_output\`, and then appends the rows to
`Dealer_Locations_core_oems_NA_expanded.xlsx` (All Dealers plus one sheet per
brand, new Locator Overlap candidates, and a `Ground Maint Collection Notes`
sheet). A pre-update copy is saved under `archive\previous_workbooks\`, and the
update is refused if the workbook is open in Excel. Use `--brands` with
`--skip-workbook` to recollect individual brands, and `--workbook-only` to
rebuild the workbook update from the saved CSVs.

Most of these locators return only the nearest N dealers (or dealers within a
fixed radius) per search. They are collected with an adaptive grid sweep that
splits a cell whenever a search hits the result cap before covering the whole
cell. Cells are searched only where the workbook already has a dealer location,
so results are geographic-search collections, not a guaranteed census. TYM's
`findatymdealer.com` was blocked by this network's web filter; TYM rows come
from the dealer feed behind TYM's official Find a Dealer page. Products hold the
locator's own product labels, normalized where they match the shared categories.
None of these locators supply county, so after the workbook update run
`fill_counties.py`, which fills blank County cells from the coordinates (US
counties, Canadian census divisions, Mexican municipios; see the County Method
sheet). The notes sheet records each brand's search counts, filters, and
limitations.

### Manufacturers sold at the same dealership

```powershell
.\.venv\Scripts\python.exe .\match_colocated_dealers.py --dry-run   # report only
.\.venv\Scripts\python.exe .\match_colocated_dealers.py             # back up and write
```

Finds listings from different manufacturers' locators that are the same
dealership location, using normalized addresses, distance (150 m), and dealer
name similarity; a one-mile radius alone is not used because separate dealers
often sit near each other. It fills Other Manufacturers (comma-separated) and a
Match Basis column on All Dealers and the per-brand sheets, and writes
`Co-location Matches`, `Co-location Review` (possible matches that were not
used), and `Co-location Method` sheets. Results and samples go to
`colocation_run.log`. It changes no other cells and refuses to run while the
workbook is open in Excel.

## Bobcat locator collection

Bobcat is paginated from its public dealer-locator index and exported as
2,619 deduplicated North American locations. The location data is in
`Dealer_Locations_revised.xlsx` on the **Bobcat** sheet and in
`Dealer_Locations_brand_research_complete.xlsx` on the **All Dealers** and
**Bobcat** sheets.

The AGCO/Fendt, Massey Ferguson, and JCB locator records have been removed from
the current deliverables. Bobcat overlap candidates remain in the revised
workbook's **Locator Overlap** sheet.

The pilot writes a SQLite database and CSV exports for dealer/group/
manufacturer tables, source evidence, manufacturer and equipment overlap,
geographic coverage, unresolved labels, data quality, summaries, and the pilot
sample. The source workbook is opened read-only; the existing Excel workbooks
are not overwritten.

## Counties

`fill_counties.py` fills blank **County** cells in
`Dealer_Locations_core_oems_NA_expanded.xlsx` from each row's latitude and
longitude with an offline point-in-polygon lookup. It never overwrites an
existing County value or changes any other column.

```powershell
.venv\Scripts\python.exe fill_counties.py --dry-run   # compute and log only
.venv\Scripts\python.exe fill_counties.py             # back up, then write
```

Close the workbook in Excel before the write run. The script backs the workbook
up to `archive\previous_workbooks`, checks that no non-County cell changed, and
adds a **County Method** sheet. It writes `county_fill_log.csv` (one row per
blank cell, with method `inside`/`nearest`/`none` and a **Coordinate Check**
flag when a point falls in a different US state or Canadian province than the
row's State/Province) and `county_fill_run.log`. Flagged rows still get the
County from their coordinates; check the coordinates or the state in the source.

Boundary sources, downloaded with `curl.exe` and cached in `boundaries_cache\`:

- United States: US Census 2023 cartographic county boundaries
  (`cb_2023_us_county_500k`, county legal name such as "Allamakee County").
- Canada: Statistics Canada 2021 Census divisions, cartographic boundary file
  (`lcd_000b21a_e`, field CDNAME, 293 divisions). When the zip on
  www12.statcan.gc.ca is blocked, the script reads the same layer from Statistics
  Canada's ArcGIS REST service (geo.statcan.gc.ca) in lon/lat and caches it as
  `CAN_cd_2021.geojson`.
- Mexico: geoBoundaries ADM2 (municipios).

Points outside every polygon (for example on a shoreline) take the nearest
polygon within `NEAREST_LIMIT_M` metres; otherwise the cell stays blank.

## Evidence and interpretation rules

- A dealer-locator listing is evidence for that OEM at the listed physical
  location, not for other brands carried there.
- An official branch-page claim remains branch-scoped. An official
  dealer-group claim remains group-scoped and is not copied to every branch.
- Exact address overlap is recorded as co-location only; it does not prove
  common ownership or cross-selling.
- Used/rental inventory is not sufficient by itself to claim authorized
  dealership status.
- The evidence-aware pilot uses exact product matches. The dataset refresh
  uses the configured aliases and conservative keyword/fuzzy matches;
  unmatched or ambiguous labels remain in review sheets rather than being
  guessed.
- Missing evidence means unknown, not absent.

## Current coverage limits

The input workbook contains 5,551 source dealer rows, not a verified census.
The Cat metadata match is conservative and depends on matching dealer name,
city, state/province, country, and nearby coordinates. Some source IDs and
websites are not retained by the existing workbook collectors. Kubota Canada
does not currently provide product categories in the collector output.

The pilot imports previously recorded brand evidence, but it does not revisit
the evidence or fetch the 45 branch websites. Therefore, independent
classification accuracy, false-positive rate, and completeness have not been
measured. Use `pilot_locations.csv` for manual branch review before expanding
website collection or treating overlap counts as market coverage.

For production expansion, add and validate source-specific adapters, retain
source IDs and raw response records, cache requests, respect locator/site terms
and rate limits, and independently review a representative sample before
publishing coverage claims.
