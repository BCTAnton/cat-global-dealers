# Cat Global Dealers: North American Dealer Data

This project collects equipment dealer locations from manufacturers' public
dealer locators (Caterpillar, Kubota, John Deere, Bobcat, Case, Yanmar, Toro, and
others), cleans them, and combines them into Excel workbooks. It also builds a
small database for studying which manufacturers share dealers.

**What the data is not:** a verified list of every dealer. Many locators return
only the nearest few dealers per search, so the results are the best coverage
we could get, not a census. "Missing" means unknown, not "does not exist".

---

## Getting started

```powershell
git clone https://github.com/BCTAnton/cat-global-dealers.git
cd cat-global-dealers
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests
```

The last command should print `OK`. You need Python 3.15 and Git installed
first (see section 2), and access to this private repository (ask the contact in
section 7).

**Where things live**

| What | Where |
|---|---|
| Code, tests, config, documentation | This GitHub repository |
| Main workbook `Dealer_Locations_core_oems_NA_expanded.xlsx` | This GitHub repository (you get it when you clone) |
| Other workbooks, CSV outputs, the SQLite database, old versions | Not shared. Ask the contact in section 7 if you need them. |
| Dealer dashboard (planned) | SharePoint |

**Updating the main workbook.** Only one person should run collectors at a time.
Git cannot combine two people's edits to an Excel file, so if two people change
it at once, one person's version has to be thrown away. Before you start, run
`git pull` to get the latest workbook. After a successful run, commit and push it:

```powershell
git pull
# ... run collectors ...
git add Dealer_Locations_core_oems_NA_expanded.xlsx
git commit -m "Refresh <brand> dealers"
git push
```

---

## 1. Where to find things

| I want to... | Go to |
|---|---|
| Look at the dealer data | **`Dealer_Locations_core_oems_NA_expanded.xlsx`** is the one main workbook. Every collector writes to it. It is in the repository. |
| See every detail of every script | `docs\REFERENCE.md` |
| Find old versions of the main workbook | Git history: `git log -- Dealer_Locations_core_oems_NA_expanded.xlsx` |

These are **not in the repository**. Ask the contact in section 7 if you need them:

| File | What it is |
|---|---|
| `Dealer_Brand_Research_Normalized.xlsx` | Product categories per dealer |
| `Dealer_Locations_brand_research_complete.xlsx` | Brand-research evidence. Needed by the product and database scripts. |
| `Cat_North_America_Locations.xls` | Cat source export. Needed by `dealer_intelligence.py`. |
| `additional_manufacturer_pilot_output\Additional_Manufacturer_Locator_Pilot.xlsx` | Linde/Toro pilot results |
| `dealer_intelligence_pilot_final\` | Dealer database (`dealer_intelligence.sqlite`, tables in `schema.sql`) and the data-quality report `pilot_validation_report.md` |

**One workbook.** Every collector and clean-up script (Wacker Neuson, Kobelco,
Hitachi, Hyundai CE, DEVELON, Yanmar, CASE, Bobcat, the ground-maintenance
brands, counties, co-location) reads and writes
`Dealer_Locations_core_oems_NA_expanded.xlsx`. Each one saves a backup first. A
collector refuses to run if its brand is already in the workbook, so nothing is
added twice. Linde is the one exception: it is deliberately kept out of the main
workbook. Its collector writes only to the output folder you give it.

The product-normalization and dealer-database scripts
(`normalize_dealer_products.py`, `dealer_intelligence.py`) still read
`Dealer_Locations_brand_research_complete.xlsx`, which is not in the repository.
Moving them to the main workbook is planned for later.

Folders in the repository:

| Folder | Contents |
|---|---|
| `config\` | Settings in JSON: equipment categories, manufacturer list, locator notes |
| `tests\` | Automated tests (87 at the time of writing) |
| `docs\` | `REFERENCE.md`, the detailed notes on every script |

Folders the scripts create on your machine. Git ignores them, so they are never uploaded:

| Folder | Contents |
|---|---|
| `*_output\` | Results from each collector run (CSV files, logs) |
| `boundaries_cache\` | Map boundary files for the county lookup, downloaded on the first `fill_counties.py` run |
| `archive\previous_workbooks\` | The backup each script saves before it edits the workbook |

---

## 2. One-time setup

You need Python 3.15 (the version the project was built and tested with) and
Git. Install both from python.org and git-scm.com, then open a new PowerShell
window. In PowerShell, from the project folder:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Check that everything works:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests
```

You should see `OK`. Only if you plan to re-collect Yanmar, also run
`.\.venv\Scripts\python.exe -m playwright install chromium`.

Use `.\.venv\Scripts\python.exe` for every command below (it makes sure the
right packages are used).

---

## 3. How the pipeline fits together

```
 Step 1: Collect            Step 2: Fill gaps        Step 3: Link & clean          Step 4: Analyze
 -------------------        ----------------         --------------------          ---------------
 collect_*.py        -->    fill_counties.py   -->   match_colocated_dealers.py -->  dealer_intelligence.py
 (one per brand group)      (blank counties)         normalize_dealer_products.py   (database + CSVs)
        |                                                    |
        v                                                    v
 Dealer_Locations_core_oems_NA_expanded.xlsx         Dealer_Brand_Research_Normalized.xlsx
```

You do not need to run every step. Most of the time you re-run **one**
collector, then steps 2 and 3.

---

## 4. Common tasks

**Before any command that edits a workbook, close that workbook in Excel.**
The scripts refuse to run (or write to a new file) if Excel has it open.
Each script saves a backup in `archive\previous_workbooks\` first.

### Refresh dealers for a group of brands

| Brands | Command |
|---|---|
| Wacker Neuson, Kobelco, Hitachi, Hyundai CE, DEVELON (already in the workbook) | `.\.venv\Scripts\python.exe .\collect_na_ce_locations.py` |
| Yanmar and CASE | `.\.venv\Scripts\python.exe .\collect_yanmar_case.py` |
| Kioti, TYM, LS Tractor, Toro, Bad Boy, Polaris, Ariens, Gravely | `.\.venv\Scripts\python.exe .\collect_ground_maintenance.py` |
| Linde (not added to the main workbook; results go to `--output-dir`. Add `--add-to-master` only if you decide to include it. Toro comes from the ground-maintenance collector) | `.\.venv\Scripts\python.exe .\collect_linde_toro_locations.py --skip-toro --output-dir .\my_linde_run` |
| Bobcat (already in the workbook; AGCO and JCB are off unless you add `--include-agco-jcb`) | `.\.venv\Scripts\python.exe .\collect_bobcat_agco_jcb.py` |

**Brands already in the workbook are refused.** To re-collect one, first delete its
sheet and its rows on `All Dealers` (keep a copy of the workbook), then run the
collector. Close the workbook in Excel before running any collector.

Useful options on the collectors: `--help` lists them. Several support
`--brands` (only some brands), `--skip-workbook` (collect CSVs only) and
`--workbook-only` (rebuild the workbook from CSVs already saved).

### Fill in missing counties

```powershell
.\.venv\Scripts\python.exe .\fill_counties.py --dry-run   # preview, writes nothing
.\.venv\Scripts\python.exe .\fill_counties.py             # back up, then write
```

Counties are worked out offline from each dealer's latitude and longitude.
Existing counties are never overwritten. Check `county_fill_log.csv` for rows
flagged "Coordinate Check".

### Find dealers that sell more than one brand

```powershell
.\.venv\Scripts\python.exe .\match_colocated_dealers.py --dry-run   # report only
.\.venv\Scripts\python.exe .\match_colocated_dealers.py             # back up and write
```

### Standardize product names

```powershell
.\.venv\Scripts\python.exe .\normalize_dealer_products.py              # first run
.\.venv\Scripts\python.exe .\normalize_dealer_products.py --overwrite   # rebuild
```

Product labels it cannot map with confidence stay blank and are listed in the
`Unmatched Products` sheet of the output for a person to review.

### Rebuild the dealer database

```powershell
.\.venv\Scripts\python.exe .\dealer_intelligence.py --output-dir .\my_new_output
```

Use a new `--output-dir` to keep earlier results.

---

## 5. Rules for reading the data

- A dealer listing proves that brand at that address. It does not prove other
  brands sold there.
- Two brands at the same address means "co-located". It does not mean the same
  owner.
- A claim on a branch's web page applies to that branch. A claim by a dealer
  group applies to the group, not automatically to every branch.
- Used or rental inventory alone does not prove a dealer is authorized.
- Treat Hyundai CE, DEVELON and CASE results as best-effort. Their locators
  only return nearby dealers per search.

---

## 6. Troubleshooting

| Problem | Likely cause and fix |
|---|---|
| Script says the workbook is open, or "Cannot write ... Close it in Excel" | Excel has the file open. Close it and re-run. |
| `git pull` or `git push` reports a conflict on the workbook | Someone else changed it at the same time. Ask them which version to keep. Do not force-push. |
| `ModuleNotFoundError` | You used plain `python`. Use `.\.venv\Scripts\python.exe`, or re-run the setup step. |
| A locator returns HTTP 403 or times out | The manufacturer or the company network may block it. Check `*_output\collection_issues.csv` and the relevant `*_log.txt`. Re-run later or from another network. |
| Yanmar collection fails | It needs a real browser. Run the Playwright install step in section 2. |
| Counties download fails | Some boundary sites are blocked. The script falls back to another source. See `docs\REFERENCE.md`, "Counties". |
| A file name starts with `~$` | Excel's temporary lock file. Ignore it. It disappears when Excel closes. |

If you break the workbook before committing, get the last committed version back:

```powershell
git restore Dealer_Locations_core_oems_NA_expanded.xlsx
```

Or copy the latest backup from `archive\previous_workbooks\` over it.

---

## 7. Questions and contact

Anton Motiashov: antonmotiashov@gmail.com

---

## 8. Known gaps

- Older workbooks (`data.xlsx`, `Dealer_Data_Normalized*.xlsx`, the pre-merge
  locator workbooks and a copy of the main workbook with Linde) were archived
  on the original project machine. They are not in the repository.
- Independent accuracy of the dealer data has not been measured. Review a
  sample of dealers before quoting coverage numbers.
- Bobcat is not in `Dealer_Brand_Research_Normalized.xlsx`, because its source
  workbook has no Bobcat rows.
- Follow each manufacturer's website terms and keep request rates low.
