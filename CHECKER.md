# Histpun Checker

The Checker audits a transcription spreadsheet (Excel `.xlsx` or Google
Sheets) against the original register scans. It colors cells in a **copy**:

| Color | Meaning |
|---|---|
| **BLUE** `9BC2E6` | strong source evidence that the existing value is correct |
| **YELLOW** `FFE699` | uncertain handwriting, ambiguous reading, missing evidence, or uncertain row alignment |
| **RED** `FF8B8B` | clear source evidence that the existing value is wrong or missing |
| **ORANGE** `F8A350` | rows swapped: the value is confirmed (as for BLUE), but it belongs to a person whose row was exchanged with another; swapping the two rows makes it right |

It never edits a value, formula, wording or row order. Only background fills
change. Explanations, source references and suggested corrections go in a
separate audit report. Cells it did not check keep their formatting.

**Skipped by default:** cells that already have a blue fill (BLUE from an
earlier run, or colored blue by a person after checking) and blank cells.
They aren't read, judged, adjudicated or recolored.

The easiest way in is the web page:

```bash
./run_checker_web.sh
```

It opens `http://127.0.0.1:8766` in your browser (section 3a). To check
any Excel file, drop it on the page, click the scans to check, and press
Run. The same checks also run
from the terminal:

```bash
./run_checker.sh --dry-run
```

---

## 1. Recommendations

### Model: Claude Opus 5.5 (`claude-opus-5-5`), effort `medium`

Checked against Anthropic's model reference (model data dated 2026-10-06)
and the installed CLI (`claude` 2.1.308, which accepts `--model` and
`--effort`):

| Model | API-equivalent price (input/output per M tokens) | Vision | Verdict |
|---|---|---|---|
| **Opus 5.5** | $4 / $20 | high-resolution tier (2576 px long edge, about 4.8k tokens per image) | **default.** Docs report it matching or beating Opus 5 on vision at default effort with fewer tokens, at 20% lower price. |
| Fable 5.1 | $10 / $50 | high-res; strongest on dense or degraded images | 2.5× Opus. Use only to escalate hard cells: `--adjudication-model claude-fable-5-1`. |
| Sonnet 5.5 | $2 / $10 | Sonnet 5 had 2576 px; not confirmed for 5.5 | Worth trying in the pilot. Switch to it for the blind passes only if it matches Opus on the human sample. |
| Haiku 5.5 | $0.10 / $0.50 | resolution not confirmed | Not recommended for judging archival cursive. |

**What I'm unsure about**
- No published benchmark covers 1910s cursive registers. Only the
  human-verified sample (section 7) can settle which model is good enough.
- Anthropic doesn't publish exactly how each model counts against
  subscription limits. I assume usage tracks API price, so Opus costs about
  2× Sonnet and Fable about 2.5× Opus.
- The Reader found `--effort low` more reliable on an older model, which
  kept trying zoom tools it didn't have. Opus 5.5 can't turn thinking off,
  and its default effort is `medium`. Compare `low` and `medium` in the
  pilot (`--effort low`).
- **Rough usage:** about 4–6 CLI calls per ledger page, compared with about
  2 for the Reader. For about 125 pages that is roughly 500–750 calls and
  12–15M input tokens (mostly images). The API-equivalent cost is around
  $100 on Opus 5.5. On a subscription this means several usage-limit
  resets. The run stops cleanly at a limit and resumes where it left off.
  `checker_cache/calls.jsonl` logs every call.
  When an adjudication reply leaves some cells out, the cells it did
  answer are kept. The missed cells stay YELLOW and are asked again on the
  next run. The reply is saved in `checker_cache/bad_replies/` so you can
  inspect it.

### Architecture: a separate package inside the Reader's repository

`checker/` lives next to `scripts/`, uses the same `.venv`, and has its own
launcher (`run_checker.sh`).

- **Shared infrastructure** (imported from `scripts/`):
  - the streaming `claude -p` call, with its whole-call deadline,
    process-group cleanup, stderr draining and usage-limit detection
  - SHA-256 image identity
  - atomic file writes and natural image ordering
- **Independent verification logic** (in `checker/`):
  - its own prompts, cache, image preparation and crops
  - row alignment and decision rules
  - spreadsheet writing
- **No Reader data is used.** A test enforces that the Checker never imports
  the Reader's prompts or pipelines, and never refers to
  `field_cache.json`, `progress*.json` or the resize cache. Reader-written
  columns such as `File Name` or `Status Notes` are never used as evidence.
- **One backward-compatible change** to `scripts/claude_cli.py`:
  - optional `model`, `effort` and extra folder arguments
  - `call_claude_structured()` for prompts that name several images
  - the full structured reply is returned
  - the Reader's own command is unchanged, and a test locks it down.

A separate application would have to copy the CLI-handling code that took
several real failures to get right.

---

## 2. How a check works

Each scanned half is read, then located, then judged. The spreadsheet is
not consulted until the blind page readings are saved.

**Blue and blank cells are skipped.**
- A cell is *blue* if its fill is any shade of blue (hue 190–250°),
  including the Checker's own `9BC2E6`. Excel theme colors and tints are
  resolved first.
- The current workbook's existing greens, reds and pinks are not blue.
- A blank cell is skipped unless it holds a formula.
- After pass 1, a half whose rows hold only blue or blank cells skips pass 2.
  Pass 1 is still needed to find its rows, but saved readings are reused.
- `--include-blue` / `--include-blank` (or the matching boxes on the web
  page) turn this off. With `--include-blank`, a blank cell where the
  register has an entry can become RED as "missing".

1. **Pass 1: blind page reading.** The whole half, at the model's resolution
   limit (2576 px). It returns:
   - the person-rows, each row's position on the page, and each column's
     position
   - the printed page number
   - every mapped field as a cell: raw text, value, ditto flag, legibility,
     and alternative readings.

   The prompt says nothing about the spreadsheet.
2. **Pass 2: blind full-resolution strips.** Crops of about 7 rows ×
   adjacent columns, taken from the original 6000 px+ scan at near-native
   resolution. The same fields are read again, still blind. Strip rows are
   matched to page rows by position, or by content when the counts differ.
3. **Ditto marks are resolved by the Checker** from the row above. The
   model's own resolution is only cross-checked.
4. **Locating each page in the sheet.** No `File Name` column, progress
   file or saved row range is used.
   - Each half is aligned against every sheet row (a local sequence
     alignment scored by field similarity).
   - It reports missing, duplicated, reordered and shifted records, blank or
     foreign rows inside a page's block, and a second block that also
     matches (a page entered twice).
   - A row counts as **strong** only if it matches on at least two fields,
     or both of its neighbours match in sequence.
5. **Page pairing.** Left N / right N+1 is only a guess based on file names.
   It is *confirmed* when both halves show the same page number, or when
   both halves land on the same sheet rows.
   - A *contradicted* or *unconfirmed* pairing turns would-be BLUE cells
     YELLOW.
   - When the name side and the offence side of a sheet row belong to
     different people, the row is reported as **halves shifted**.
   - Its right-hand cells are then judged against the person *named* on
     that row.
   - **Swapped rows** (`find_swaps` in `checker/align.py`): two sheet rows
     that each hold the person who belongs on the other. Example: row 7
     holds the register's 5th person and row 11 the 1st, while the rows
     around them are in order.
     - The rows may be next to each other or far apart on the page.
     - All four comparisons must be decisive. Each person matches the other
       row strongly (at least two fields, similarity ≥ 0.8). Each matches
       their own row clearly worse. The rows around them say where each
       one belongs.
     - A single record moved to another place is not a swap. It stays a
       reordered or shifted finding.
     - Each half of the page is checked separately. When only one half's
       columns were exchanged (for example only the names), that half goes
       orange and the other half is judged where it is.
6. **Decision** (`checker/verdict.py`):
   - **BLUE** needs all of these:
     - the sheet value matches the register under the conventions below
     - the page reading and the strip reading agree
     - both readings are clear, with no plausible alternative
     - the row alignment is strong.

     The model calling a reading "clear" is necessary but never enough. One
     reading alone never gives BLUE, and neither does repeated agreement.
   - **RED** needs both of these:
     - the blind readings disagree with the sheet
     - a **pass 3 adjudication** finds the sheet value *inconsistent* with
       the handwriting.

     The adjudication shows a full-resolution crop with the target row
     marked in the margin. The model writes its own transcription first,
     then judges each candidate. Candidates are unlabelled and shuffled,
     and include the sheet value. A blank sheet cell where the register has
     an entry, or a sheet value where the register is blank, is judged the
     same way.
   - **YELLOW** covers everything else: uncertain or illegible handwriting,
     readings that disagree, a disputed or undecided difference, uncertain
     alignment, an unresolvable ditto, a cell not confirmed at full
     resolution, or an abbreviation difference (unless declared a
     convention).
   - **ORANGE** marks a cell in a swapped pair that would otherwise be
     BLUE. It needs the same evidence as BLUE: two clear, agreeing
     readings. A cell that is wrong even for the person it holds is still
     RED or YELLOW, so one swapped row can mix orange and red.
7. **Recheck, then color.**
   - The copy is built from exactly the bytes the decisions were made on.
   - If the file changed during the run, everything is decided again from
     the new version, using cached readings only. Changed cells can't be
     adjudicated in that case, so they are never BLUE or RED.
   - Every target cell's value is compared once more before writing.
8. **Proving nothing else changed.** The `.xlsx` is patched at the XML level:
   - new fills and cell formats are *appended* to `styles.xml`
   - only the `s="…"` attribute of each target cell changes.

   Every other file in the package is copied byte for byte. Afterwards the
   Checker compares every cell of every sheet in the original and the copy:
   values, formulas, fonts, borders, number formats, conditional formats,
   merges and validations. If anything else differs, the copy is deleted.

### Conventions (not errors)

- Ditto marks are written out as the value they repeat.
  - The whole-page reading often misses a small ditto mark and sees a
    blank cell. When the full-resolution reading clearly sees the mark,
    the whole-page reading resolves it from its own reading of the row
    above. The cell can only be BLUE if both readings then give the same
    value. If the sheet differs, the cell gets a second look and can turn
    RED. A ditto mark that only the whole-page reading sees stays YELLOW.
  - A ditto mark typed into the sheet (`"` or `do.`) is judged as the
    value of the sheet row above. The sheet itself is not changed.
- Repeat-offence counters are left out of Offence: `(2nd)`, `(3)`, or a
  trailing `2`. Counts and sentence lengths are left out too:
  `Burglary 2 counts 6 years each` = `Burglary`, and so are `(2 counts)`,
  `1 yr. 6 mos.`, `consecutive` and `life`. Ages (`between 12 and 18
  years of age`) and acts (`Act 9 of 1912`) stay part of the offence.
- Differences in case, spacing or punctuation don't count, and `&` = `and`.
- `Shoemaker, George` = `George Shoemaker`.
- Ages compare as numbers (`21` = `21.0`), and dates compare as dates.
- Writing out an abbreviation (`La.` → `Louisiana`, `Griff` → `Griffe`) is
  YELLOW, with the register's form suggested. Set
  `conventions.accept_abbreviation_expansion` to `true` if this is
  intentional.

### Column mapping

`checker/config.py`, `"columns"`, maps fields to columns. Each field lists
header names to try, in order; the first one found wins. A header matches
exactly, or else ignoring case, spaces and punctuation, so `NAME`,
`Race / Complexion` and `Imprisonment day` are recognised. Other spellings
are listed too, for example `Offense`, `Place of Birth`, `Nativity`,
`Date Received`, `Address`.

| Field | Old workbook | New workbook (`build_workbook.py`) |
|---|---|---|
| Name, Age, Birthplace, Parish | same names | same names |
| Race/Complexion | `Race` | `Race` |
| Offence | `Crime` | `Offence` |
| Residence | `Home Address` | `Residence` |
| Time of Conviction | `Imprisonment Day` + `Month` + `Year`* | `Time of Conviction` |
| Occupation, When Received | not in the sheet, so not checked | same names |

\* Checked against scan `53.jpg` (page 24). The old workbook's
"Imprisonment" date is the register's **Time of Conviction**: for example,
Ben Joseph's is June 10/1912, while his When Received is in October. When
the Day cell holds a whole date, only that cell is checked.

---

## 3. Commands

| Command | What it does |
|---|---|
| `./run_checker.sh --dry-run` | Shows the plan: column mapping, pages, cached and needed readings. No Claude calls, no files. |
| `./run_checker.sh --images 100.jpg,101.jpg` | Checks one ledger page. A page's other half is included automatically. |
| `./run_checker.sh --range 90-120` | Checks scans whose file number is 90–120. |
| `./run_checker.sh --fields name,age` | Checks only these fields; only the halves they're on are read. |
| `./run_checker.sh --limit 3` | Checks only the first 3 selected pages. |
| `./run_checker.sh --no-read` | Colors and reports from cached readings only, with no Claude calls. Use it to rebuild a full annotated copy after partial runs. |
| `./run_checker.sh --skip-names` | Doesn't check or color the Name column; it keeps its colors. Names are still read, to find the rows, so saved readings are reused and the other columns get the same colors as a normal run. On the web page: the **Check names** switch on the Run card. |
| `./run_checker.sh --no-adjudicate` | Skips pass 3. Probable errors stay YELLOW. |
| `./run_checker.sh --spreadsheet checker_output/<copy>.xlsx` | Continues from a colored copy: its blue cells are skipped, and the new copy keeps every color. |
| `--include-blue`, `--include-blank` | Also check blue cells or blank cells. Both are skipped by default. |
| `./run_checker.sh --out FILE.xlsx` | Sets where the annotated copy goes. Default: `checker_output/<name>.checked-<time>.xlsx`. |
| `./run_checker.sh --in-place` | Colors the original instead of a copy. Backs it up to `backups/` first, and refuses if Excel has the file open. |
| `./run_checker.sh --spreadsheet URL` | Uses a Google Sheet (see below), another `.xlsx`, or `gsheet:<id>`. `--sheet NAME` (or a 0-based number) picks the tab, and `--header-row N` says which row holds the headers (default 1). |
| `--model`, `--effort`, `--adjudication-model` | Override the model choice. Cached readings are kept per model. |
| `--config FILE.json` | Overrides any default in `checker/config.py` (paths, palette, conventions, columns). |

Exit code `0` means done. `2` means the run stopped early, at a usage limit
or after two failures in a row. **Re-run the same command to resume**:
every finished reading is reused.

Each run writes:
- `checker_output/<name>.checked-<time>.xlsx`: the annotated copy
- `<name>.checked-<time>.audit.md`: the summary:
  - totals per column
  - the page and pairing table
  - every alignment finding
  - every RED cell with its suggested correction
  - every pair of swapped rows (ORANGE), with its number of orange cells
  - YELLOW cells counted by reason
  - what was not checked
  - existing fills and conditional formats
- `<name>.checked-<time>.audit.csv`: one row per checked cell, with the
  sheet value, both readings, the adjudication, the suggestion, the source
  image and page row, the crop file, and the cell's **original fill** (so
  any color can be undone).

**Existing formatting.**
- The Checker's shades differ from the workbook's existing pure-red
  (`FF0000`) fills.
- Every colored cell's original fill is recorded in the CSV.
- Conditional formatting draws over static fills, so cells covered by a CF
  rule with a fill are listed in the report.
- The report also warns if the workbook already used one of the Checker's
  colors.

**Excel note.** The Checker reads the file on disk. Save your edits in Excel
before a run.

### Google Sheets

1. Install the client libraries:

   ```bash
   .venv/bin/pip install google-api-python-client google-auth-oauthlib
   ```

2. Set `"google_credentials"` in a config file to your OAuth client JSON.

The Checker copies the spreadsheet in Drive and colors the copy. Every
request it sends has the field mask `userEnteredFormat.backgroundColor`, so
the API can't change anything else. Values and formulas are compared before
and after. If you'd rather not grant Drive access, use File → Download →
.xlsx and check that file.

---

## 3a. The web page

```bash
./run_checker_web.sh
```

It works like the Reader's page (`./run_web.sh`) and uses the same
stylesheet. It listens on `127.0.0.1:8766` only, every request needs a
token embedded in the page, commands come from a fixed list with validated
options, and one command runs at a time.

| Tab | What it shows |
|---|---|
| **Overview** | Scans, saved readings, the latest run's blue/yellow/orange/red counts and skipped cells, the latest colored copy (Open / Show in Finder), what needs you, and every run so far |
| **Results** | Every checked cell of a run, filtered by color, column or text. Click a cell to see both readings, the adjudication, the suggested correction and **the scan crop** |
| **Pages** | Pairing per page, and alignment findings (shifted, missing, duplicated, reordered and swapped rows) |
| **Run** | Three steps. **1 Spreadsheet**: drop an .xlsx, or pick the original, one you added, or a colored copy (the latest by default). **2 Scans**: click the scans to check (shift-click for a whole stretch, "Choose in Finder…", a number range, All, or Not read yet). **3 Run**: shows what will be checked, in order, then the Run button. "More options" holds Re-color / Dry run, model, effort, fields, skip blue/blank, adjudicate and the matching terminal command. The output appears live, with Stop |
| **Login** | Whether the `claude` CLI is signed in, its version and sign-in method |
| **How it works** | The steps and what the colors mean |

**Picking scans.** Only the scans you pick are checked, always in page
order (by file number), whatever order you clicked them in. Picking
`1.jpg` and `50.jpg` checks just those two: the scans in between are
skipped unless you pick them too (shift-click picks a whole stretch). A
page's other half is read as well when its fields are checked; it's shown
with a dashed outline. A green dot marks scans read before, which need few
or no new Claude calls. "Choose in Finder…" only uses the names of the
files you choose; nothing is uploaded, and names that aren't in the scan
folders are skipped.

**Scan folders.** All scans are in `images/`: even file numbers are left
pages, odd numbers right pages (`halves_by_number`, on by default). A file
whose number doesn't fit its folder's half is left out and listed in a note.
With `halves_by_number` set to false, each folder's files are taken as that
folder's half instead (the old two-folder layout). Then, if the left folder
is empty but the right folder holds neighbouring numbers, a run stops before
any Claude call, because the left halves would be read as right halves.

**Checking your own Excel file.** Drop an `.xlsx` on the box on the
Overview or Run tab, or click it to choose one. Then press Run.
- The page stores the file unchanged in `checker_uploads/`. A run only
  reads it from there. The colored copy goes to `checker_output/`, named
  after the file, as usual.
- It finds the right worksheet and header row by itself: the sheet and
  row (among the first 10) whose headers cover the most register fields.
  You can change both.
- It lists which fields it found a column for, and which it didn't.
  Fields without a column aren't checked. Rename a header if one wasn't
  recognised.
- Adding the same file again reuses it. A different file with the same
  name is saved as `name (2).xlsx`.
- The file is compared with the register scans set up in the config, so
  it must be a transcription of those pages.
- Only `.xlsx` works. Save an old `.xls` or a Google Sheet as `.xlsx`
  first, or pass a Google Sheet with `--spreadsheet` in the terminal.

**Sign-in problems** are handled on the Login tab:
- **Check sign-in** runs `claude auth status`. It uses no usage.
- **Test with a tiny call** asks the model to reply "OK". It uses a very
  small amount of usage, but catches what the status can't: an expired
  session, a plan without that model, or a usage limit.
- **Sign in here** runs `claude auth login --claudeai` and shows its
  output. If it asks for a code, paste it into the box.
- **Open Terminal to sign in** is for when the CLI needs a real terminal.

A run that hits a sign-in error stops at once with `LOGIN PROBLEM`, and the
Overview points to the Login tab. Runs started from the page remove
`ANTHROPIC_API_KEY` / `ANTHROPIC_AUTH_TOKEN` from their environment, so the
CLI always uses the subscription sign-in, never API billing.

A good routine:
1. Check a few pages.
2. Fix values in the spreadsheet yourself, and color a cell blue once
   you've verified it.
3. Run again on the latest colored copy. Blue and blank cells are skipped,
   and saved readings are reused.

Each run also writes `<name>.audit.json`, the summary the page reads.

## 4. Caches and invalidation

`checker_cache/` is separate from everything the Reader keeps:

| Folder | Contents | Keyed by |
|---|---|---|
| `page/` | pass-1 replies | image SHA-256, prompt version, model, effort, fields, resolution |
| `strips/` | pass-2 replies | the same, plus the strip boxes |
| `adj/` | pass-3 replies | the same, plus the row, the field, the crop and **the sheet value being judged** |
| `prepared/`, `crops/` | the images actually sent | |
| `calls.jsonl` | every CLI call: pass, image, model, outcome | |
| `state.json` | the last run's per-cell results | |

- A re-photographed scan, a new prompt, a different model, or an edited
  cell simply misses the cache. Only the affected replies are requested
  again.
- Verdicts are never cached. They are recomputed from the current
  spreadsheet on every run.
- Every reply is saved atomically the moment it arrives, so an interrupted
  run loses at most one call.

---

## 5. Files

```
run_checker.sh            launcher (.venv/bin/python -m checker)
checker/cli.py            arguments
checker/config.py         defaults, palette, conventions, column mapping
checker/run.py            orchestration, pairing, row identity, recheck + write
checker/vision.py         the three prompts/schemas; calls scripts/claude_cli.py
checker/scans.py          scan discovery, pairing hypothesis, prepared images, crops
checker/align.py          content-based row alignment and anomaly detection
checker/normalize.py      conventions: ditto, counters, names, ages, dates, abbreviations
checker/verdict.py        BLUE / YELLOW / RED rules (ORANGE is set in run.py for swapped rows)
checker/sheet_xlsx.py     .xlsx reading, XML-level coloring, verification
checker/sheet_gsheets.py  Google Sheets adapter
checker/report.py         audit CSV + Markdown
checker/store.py          the Checker's cache
checker/web_app.py        the local web server (run_checker_web.sh)
checker/web/              the page: index.html, app.js, checker.css (plus the Reader's web/app.css)
checker_uploads/          spreadsheets added on the web page (stored unchanged)
run_checker_web.sh        launcher for the web page
tests/test_checker.py     tests (fake CLI, temporary scans and workbooks)
tests/test_checker_web.py web page tests (token/host checks, validation, sign-in, runs from the page)
tests/fake_claude_checker.py
```

## 6. Tests

```bash
.venv/bin/python -m unittest discover -s tests
```

The tests use a fake `claude`, called by absolute path, plus temporary
images and temporary workbooks. They never contact Claude or touch the real
workbook, scans or caches. They cover:
- a correct sheet giving all BLUE, with only fills changing
- RED for wrong and missing values, with suggestions
- YELLOW for uncertain handwriting, disagreeing readings, abbreviations and
  disputed differences
- ditto and counter conventions
- right-hand columns shifted by one row
- missing, duplicated and reordered records
- swapped rows (near, far, at a page's edges, only one half's columns),
  orange with a real error inside staying red, and a moved row not
  counted as a swap
- contradicted page pairing
- an interrupted run (usage limit plus a crash) that resumes without
  re-reading
- dry run, `--no-read`, and selecting by field or image
- cache invalidation after a scan change or a cell edit
- a file edited between deciding and coloring
- `--in-place` backup
- the Google Sheets field mask
- the Reader's unchanged CLI command, and the Checker's independence from
  Reader data
- skipping blank cells and blue cells (the Checker's blue, and blue colored
  by a person), and re-running on a colored copy without a full-resolution
  pass for all-blue pages
- an expired sign-in stopping the run after one call
- the web page:
  - token and host checks
  - option validation
  - refusing files outside the output and crop folders
  - sign-in status
  - the test call, with the API key removed
  - a sign-in that asks for a pasted code
  - a dry run started from the page, then its results and crop images
  - adding a spreadsheet: finding the worksheet, header row and renamed
    columns, refusing non-.xlsx and damaged files, reusing or numbering
    same-named files, and a full check of an added file laid out
    differently from the original (values and the stored file unchanged)

Every write test checks that no value or formula changed.

## 7. Before a full run: a human-verified sample

Don't run the whole register until the Checker's colors have been measured
against human judgment.

**Sample: 6 ledger pages, about 120 people, about 900 checked cells.**

| Scans | Why |
|---|---|
| `53.jpg` (page 24, right half only) | Real hard cases. Dertriede Pellerin's offence reads like "Burglary (2) and Larceny", but the sheet says "Larceny". Ben Joseph's conviction date (June) is out of sequence. |
| `71.jpg` (right half only) | Had a past alignment repair (`backups/…before_71jpg_fix…`). |
| `90.jpg` + `91_copy.jpg` | The right half has a non-standard file name, which tests that pairing is confirmed by page number and row content, not file name. |
| `100.jpg` + `101.jpg` | An ordinary page with both halves. |
| `240.jpg` + `241.jpg` | A page the Reader needed extra crops for (`.resize_cache/crops241`). |
| `298.jpg` + `299.jpg` | A late page; later handwriting and dates. |

Run it on a **scratch copy** of the workbook with 8–10 known errors planted:
- two swapped rows
- one changed letter in a name
- one blanked age
- one offence moved down a row
- one wrong parish

Note that the sheet's rows 3–4 (`Tom Reid`, `Eliza Grant`) differ from the
older copy in the parent folder and look planted already. Keep a list of
every planted change. Then run:

```bash
./run_checker.sh --spreadsheet scratch.xlsx --images 53.jpg,71.jpg,90.jpg,100.jpg,240.jpg,298.jpg
```

**Human ground truth.** A person checks each sample cell on the scan
without seeing the Checker's colors, and records three things: the correct
reading, whether the sheet is right (yes / no / unreadable), and whether
the row is aligned. A spreadsheet with one row per cell is enough.

**Measure** (colors from the audit CSV against the human file):

| Metric | Target |
|---|---|
| BLUE precision: BLUE cells that really are correct | ≥ 99% |
| RED precision: RED cells that really are wrong | ≥ 90% |
| Error recall: wrong cells marked RED or YELLOW | ≥ 95% (RED alone ≥ 70%) |
| YELLOW rate: the human review workload | < 15% |
| Planted alignment errors reported | all of them |
| Calls and usage per page (`calls.jsonl`) | within budget |

Then repeat with `--model claude-sonnet-5-5` and with `--effort low`. Cached
readings are kept per model, so runs don't overwrite each other. Choose the
cheapest setting that meets the targets, and only then run the full
register in chunks (`--range`).
