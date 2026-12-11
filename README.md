# Cat Global Dealers: North American Dealer Data

This project collects equipment dealer locations from manufacturers' public
dealer locators (Caterpillar, Kubota, John Deere, Bobcat, Case, Yanmar, Toro, and
others), cleans them, and combines them into Excel workbooks. It also builds a
small database for studying which manufacturers share dealers.

**Data last refreshed:** 11 December 2026, with `refresh.py` for every group.
The main workbook has **22,446** dealer locations across 19 brands. Caterpillar,
Kubota and John Deere are from the original collection, because they have no
refresh collector.

**What the data is not:** a verified list of every dealer. Many locators return
only the nearest few dealers per search, so the results are the best coverage
we could get, not a census. "Missing" means unknown, not "does not exist".

---

## Getting started

### If you received this project as a zip file (most likely)

**You do not need Git or GitHub.** You only need Python 3.15, from
python.org. During install, tick "Add python.exe to PATH".

1. Unzip `cat-global-dealers_handover_<date>.zip` to a normal local folder, for
   example `C:\Users\<you>\cat-global-dealers`. Do not run it from inside the
   zip, from OneDrive or from a synced SharePoint folder, because Excel file
   locks cause errors there.
2. Double-click **`setup.bat`**. It creates the Python environment, installs the
   packages (this needs internet) and runs the tests. It should end with
   "Setup complete." Run it again any time something seems broken.
3. Open `Dealer_Locations_core_oems_NA_expanded.xlsx` for the data, and see
   section 4 for how to run each script.

If you prefer typing commands, `setup.bat` does the same as:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests
```

**Keep your own backups.** Without Git, the only history is the automatic
backup each script saves in `archive\previous_workbooks\` before it edits the
workbook. Zip up the folder now and then if you share it with others.

The zip has **everything**: the code, the main workbook, the extra files that
are not on GitHub (see section 1), the `archive\` backups and the full Git
history. It does not include `.venv` (step 2 rebuilds it) or `boundaries_cache\`
(`fill_counties.py` downloads it again on its first run).

**Optional: put the project on GitHub again** to track changes. This needs Git,
from git-scm.com:
create an empty private repository, with no README, then run these from the
project folder:

```powershell
git remote set-url origin https://github.com/<account>/<repo>.git
git push -u origin main
```

Only the code, docs and main workbook go up. `.gitignore` keeps the other files
local.

### If you have access to the GitHub repository

This needs Python 3.15 and Git.

```powershell
git clone https://github.com/BCTAnton/cat-global-dealers.git
cd cat-global-dealers
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests
```

This link may stop working after the original author leaves. If it does, use
the zip.

**Where things live**

| What | GitHub | Handover zip |
|---|---|---|
| Code, tests, config, documentation | Yes | Yes |
| Main workbook `Dealer_Locations_core_oems_NA_expanded.xlsx` | Yes | Yes |
| Other workbooks, the dealer database, the data-quality report, old versions | No | Yes |
| Dealer dashboard (planned) | No. It will go on SharePoint. | No |

**Updating the main workbook.** Only one person should run collectors at a time,
and everyone should work from the same latest copy of the workbook. Two people's
edits to an Excel file cannot be combined, so one version would have to be
thrown away.

*Without GitHub:* just run the scripts (section 4). Each one saves a backup
first. Share the updated workbook, or a fresh zip of the folder, when you finish.

*With GitHub:* run `git pull` first to get the latest workbook. After a
successful run, commit and push it:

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
| Find old versions of the main workbook | `archive\previous_workbooks\` (automatic backups), or with Git: `git log -- Dealer_Locations_core_oems_NA_expanded.xlsx` |

These are **not on GitHub**, but they are in the handover zip. If you only have
the GitHub copy, ask the contact in section 7:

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
`Dealer_Locations_brand_research_complete.xlsx`, which is in the zip but not on GitHub.
Moving them to the main workbook is planned for later.

Folders in the repository:

| Folder | Contents |
|---|---|
| `config\` | Settings in JSON: equipment categories, manufacturer list, locator notes |
| `tests\` | Automated tests (100 at the time of writing) |
| `docs\` | `REFERENCE.md`, the detailed notes on every script |

Folders the scripts create on your machine. Git ignores them, so they never go
to GitHub. The handover zip includes `archive\` and the output folders:

| Folder | Contents |
|---|---|
| `*_output\` | Results from each collector run (CSV files, logs) |
| `boundaries_cache\` | Map boundary files for the county lookup, downloaded on the first `fill_counties.py` run |
| `archive\previous_workbooks\` | The backup each script saves before it edits the workbook |

---

## 2. One-time setup

You need Python 3.15, the version the project was built and tested with, from
python.org. During install, tick "Add python.exe to PATH". Git, from
git-scm.com, is only needed if you use GitHub.

Then double-click `setup.bat` in the project folder. It creates `.venv`,
installs the packages and runs the tests, and it should end with "Setup
complete." The manual equivalent, from PowerShell in the project folder, is:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests
```

The last command should print `OK`.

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

You do not need to run these steps by hand. `refresh.py` (section 4) runs a
group's collector and then steps 2 and 3 for you.

---

## 4. Common tasks

**Before any command that edits a workbook, close that workbook in Excel.**
The scripts stop with an error if Excel has it open. Each script saves a backup
in `archive\previous_workbooks\` first.

**How to run a command:** open the project folder in File Explorer, click the
address bar, type `powershell` and press Enter. A PowerShell window opens in the
right folder. Paste the command and press Enter.

### Update the dealer data (refresh a group of brands)

Use **`refresh.py`**. It is one command per group of brands:

| Brands | Command |
|---|---|
| Kioti, TYM, LS Tractor, Toro, Bad Boy, Polaris, Ariens, Gravely | `.\.venv\Scripts\python.exe refresh.py ground-maintenance` |
| Wacker Neuson, Kobelco, Hitachi, Hyundai CE, DEVELON | `.\.venv\Scripts\python.exe refresh.py construction` |
| Yanmar and CASE | `.\.venv\Scripts\python.exe refresh.py yanmar-case` |
| Bobcat | `.\.venv\Scripts\python.exe refresh.py bobcat` |

What `refresh.py` does for you:
1. Saves a backup of the workbook in `archive\previous_workbooks\`.
2. Collects the group's dealers from the manufacturers' websites.
3. Replaces the group's old rows and sheets with the new ones. Other brands are
   not touched.
4. Fills in counties and redoes the "Other Manufacturers" co-location columns.
5. Prints the row count for each brand, before and after.

If collection fails part-way, or a brand comes back with less than half its
previous dealers (usually a blocked website, not real closures), the workbook is
put back exactly as it was.

Tips:
- **Try `--dry-run` first**, for example
  `.\.venv\Scripts\python.exe refresh.py bobcat --dry-run`. It shows the steps and
  current row counts, and changes nothing.
- **Leave the window open until it says "Done".** On 11 December 2026 the
  groups took about 4 minutes (construction), 5 minutes (yanmar-case),
  7 minutes (bobcat) and 35 minutes (ground-maintenance). Slow websites can make
  it take longer.
- **Update the "Data last refreshed" line** at the top of this README when you finish.
- Ground maintenance only: `--brands Toro Kioti` re-collects just those brands.
  The others are re-added from their last saved results.
- Yanmar's locator only works in a real browser. `yanmar-case` briefly opens a
  **Microsoft Edge** window. Leave it alone and it closes by itself. If Edge
  can't be used, the collector reuses the saved Yanmar data and says so in its
  output. Add `--no-live-yanmar` to skip the browser on purpose.
- Caterpillar, Kubota and John Deere have no collector in this project and stay
  as they are.

Other collectors:
- **Linde** is kept out of the main workbook on purpose. Run
  `.\.venv\Scripts\python.exe .\collect_linde_toro_locations.py --skip-toro --output-dir .\my_linde_run`
  for a separate Linde file.
- The individual `collect_*.py` scripts can still be run directly. Each one
  refuses to add a brand that is already in the workbook, which is why
  `refresh.py` removes the old rows first.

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
| `setup.bat` says Python was not found | Install Python 3.15 from python.org with "Add python.exe to PATH" ticked, then run `setup.bat` again. |
| `ModuleNotFoundError` | You used plain `python`. Use `.\.venv\Scripts\python.exe`, or run `setup.bat` again. |
| Searches fail with "certificate verify failed" or "unable to get local issuer certificate" | The company network inspects HTTPS traffic with its own certificate. The collectors download through Windows' `curl.exe`, which trusts the Windows certificate store, so this should not happen. If it does, run the refresh from a different network. Do not turn certificate checks off. |
| A locator returns HTTP 403 or times out | The manufacturer or the company network may block it. Check `*_output\collection_issues.csv` and the relevant `*_log.txt`. Re-run later or from another network. |
| Yanmar says "live refresh failed" and uses saved data | The collector drives Microsoft Edge. Check that Edge is installed and opens normally, and do not close the Edge window it opens. |
| Counties download fails | Some boundary sites are blocked. The script falls back to another source. See `docs\REFERENCE.md`, "Counties". |
| A file name starts with `~$` | Excel's temporary lock file. Ignore it. It disappears when Excel closes. |

**If you break the workbook:** copy the newest backup from
`archive\previous_workbooks\` over `Dealer_Locations_core_oems_NA_expanded.xlsx`.
Close Excel first. If you use Git, you can also run
`git restore Dealer_Locations_core_oems_NA_expanded.xlsx` to get the last
committed version.

---

## 7. Questions and contact

Anton Motiashov: antonmotiashov@gmail.com

---

## 8. Known gaps

- Older workbooks (`data.xlsx`, `Dealer_Data_Normalized*.xlsx`, the pre-merge
  locator workbooks and a copy of the main workbook with Linde) are in
  `archive\previous_workbooks\` in the zip. They are not on GitHub and are not
  used by any script.
- Independent accuracy of the dealer data has not been measured. Review a
  sample of dealers before quoting coverage numbers.
- Bobcat is not in `Dealer_Brand_Research_Normalized.xlsx`, because its source
  workbook has no Bobcat rows.
- Follow each manufacturer's website terms and keep request rates low.
