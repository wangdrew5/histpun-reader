# How this pipeline works

**Easiest way in:** `./run_web.sh` opens a local web page with the status of
every page and field, a diagram of the pipeline, a "needs you" list, and a
Run tab where you tick the columns and pick the scans to read (section 9). It runs the same scripts,
so everything in this document still applies.

Two scripts fill in your convict-register spreadsheet from scanned ledger
pages, and three more export readings to their own files, all using the
`claude` CLI's built-in vision (your subscription login — no OCR engine, no
separate API billing):

All scans are in one folder, `images/`. **Even file numbers are left-hand
pages, odd numbers right-hand pages** (`90.jpg` + `91.jpg` is one page), so
each script takes only its half's numbers (`page_half` / `list_images` in
`scripts/common.py`). Both configs point at `images/`. Scans moved there from
the old `images_complexion/` folder keep their finished fields: the field
cache moves a record to the new path when the file's contents are identical.

| Script | Reads from | Writes to | Command |
|---|---|---|---|
| `scripts/process_reports.py` | `images/`, odd numbers (right-hand pages: Offence/Parish/Residence) | Crime, Parish, Home Address, Status Notes, File Name | `./run_batch.sh` |
| `scripts/process_complexion.py` | `images/`, even numbers (left-hand pages: Name/Age/Complexion) | Race, Status Notes (appended) | `./run_complexion_batch.sh` |
| `scripts/export_complexion.py` | `images/`, even numbers | a separate `complexion_export.xlsx` (Image, Complexion) — never the main workbook | `./run_complexion_export.sh` |
| `scripts/export_age_birthplace.py` | `images/`, even numbers | a separate `age_birthplace_export.xlsx` (Image, Row Number, Age, Birthplace, Status, Notes) | `./run_age_birthplace_export.sh` |
| `scripts/export_conviction.py` | `images/`, odd numbers | a separate `conviction_export.xlsx` (Image, Row Number, Occupation, Time of Conviction, When Received, Status, Notes) | `./run_conviction_export.sh` |
| `scripts/build_workbook.py` | the field cache (both halves); with `--read-missing` also the images | a **new** workbook, `convict_records_new.xlsx` by default: one row per person, never the old workbook | `./run_new_workbook.sh` |
| `scripts/read_cards.py` | `cards/` (single-page convict cards, one person per scan); with `--read-missing` also the images | `card_cache.json` and a separate `card_records.xlsx` (section 15) | `./run_cards.sh` |
| `scripts/web_app.py` | everything above (read only) | nothing itself; it runs the commands above | `./run_web.sh` |
| `scripts/migrate_tracking.py` | the old progress files, workbook, and `complexion_export.xlsx` (read only) | `field_cache.json` (only with `--apply`) | `./run_tracking_migration.sh` |

All exports take `--only FILENAME`, `--limit N`, `--config PATH`, and
`--out PATH`. Every reading, from any command, is saved first to one shared
**field cache** (`field_cache.json`, section 6), so no field is paid for
twice.
The scripts are just entry points. What they share lives in six small
modules next to them (see the file map), and no script imports another. They all follow the same safety philosophy: **never guess, never
overwrite real data, stop rather than silently misalign.**

On purpose, they handle a failed image differently:

| | crime (`run_batch.sh`) | complexion (`run_complexion_batch.sh`) | the three exports |
|---|---|---|---|
| Claude error / malformed reading on one image | record it, **continue** | **stop** the run | skip it; **stop after two in a row** |
| New field's row count disagrees with fields already done for that image | record it, **continue** | **stop** | **stop** |
| Claude CLI signed out, or a usage limit | **stop** at once; that image goes back to pending | **stop** at once | **stop** at once; that image goes back to pending |
| Crash in the middle of writing a page | **manual**: y/N prompt next run, clean up by hand | **automatic**: resumes from the saved reading | n/a: the export is rebuilt from the cache and swapped in whole |

---

## 1. The shared modules

### Reading an image with Claude (`claude_cli.py`)

`call_claude_vision(image_path, add_dir, schema, prompt_template, on_row=...)`
is the one function all three scripts use to actually talk to Claude. It:

1. **Downscales the image first.** Full-resolution scans from your camera are
   6000px+ on the long edge — that's pure latency, not legibility. Every
   image gets resized to 2200px on its long edge before being sent (verified
   by eye that text is still fully readable at that size). Resized copies are
   cached in `scripts/.resize_cache/`, keyed by a hash of the *full source
   path* (not just the filename) so two different folders can both contain a
   file named e.g. `45.jpg` without colliding.

2. **Shells out to the `claude` CLI** in streaming JSON mode, with a specific
   set of flags chosen for speed and correctness:
   - `--json-schema` — forces the reply into the exact structure we need
     (see schemas below), so there's no fragile text-parsing.
   - `--allowedTools Read` — the model can only read the image, nothing else.
   - `--strict-mcp-config` / `--disable-slash-commands` — skips loading
     unrelated project integrations (Gmail, Drive, etc.) and skill
     definitions that add startup latency for zero benefit here.
   - `--effort low` — tested head-to-head against default effort: default
     effort spiraled into dozens of turns trying to zoom into the image via
     tools it didn't have permission to use, burned ~$1.20 in usage, and
     still hit a rate limit without finishing. Low effort finished cleanly in
     under two minutes with equivalent-quality output. For this kind of
     "read and transcribe" task, low effort is more *reliable*, not just
     faster.
   - `--exclude-dynamic-system-prompt-sections` — keeps the cached prompt
     prefix byte-identical across every call, so repeated calls increasingly
     hit Anthropic's prompt cache instead of re-paying for it.
   - `--no-session-persistence` — each image is a one-off; no need to save a
     resumable session to disk.

3. **Streams the response live.** Rather than blocking silently for minutes,
   it watches the raw JSON stream for each new `"row_number":` key as it's
   generated and calls `on_row(n)` — this is what prints
   `reading row 7 of 45.jpg ...` live in your terminal instead of leaving you
   staring at a frozen screen.

4. **Enforces one deadline over the whole call** (`CLI_TIMEOUT_SECONDS`,
   600s): launch, streaming, and exit. A CLI that stalls mid-stream is
   stopped instead of hanging the batch. stderr is read on its own thread so
   a noisy CLI can't fill the pipe and freeze. The CLI runs in its own
   process group; on a timeout, an error, or Ctrl+C, that whole group is
   terminated (then killed if it ignores that) before the script moves on.
   The streaming part lives in `run_cli_stream()`.

5. **Classifies the outcome** into one of three buckets: `ok` (got rows),
   `rate_limit` (subscription/session limit hit — this is detected by
   pattern-matching the CLI's own error text, and the human-readable reset
   message like *"You've hit your session limit · resets 8:40pm"* is
   extracted and shown to you directly), or `error` (anything else — a
   timeout, a malformed response, a crash).

### The prompt, and why it says what it says (`prompts.py`)

Both pipelines' prompts converged on the same hard-won rules after real
mistakes surfaced in your actual ledger:

- **"Most pages are ruled for 21 entries — a common count, not a required
  one."** Used as a one-time self-check: if the count isn't 21, re-scan once
  for a split or merged row, then report the true count. The model is told
  never to force a page to 21.
- **"Use the date/age column as ground truth for row count, not the
  crime/complexion text."** The original failure mode: a long crime
  description wrapping onto a second handwritten line got misread as a
  *second person*, splitting one real row into two. Fields like "When
  Received" or "Age" are always exactly one value per person and never wrap,
  so they're a much more reliable anchor for "how many rows are actually
  here" than the free-text columns.
- **"Ditto marks are legible, not a reason to flag."** Early runs flagged
  almost every row for review because standard ledger shorthand (`"`, `do.`,
  `Same`) was treated as uncertain. It isn't — it's a normal, confidently
  resolvable convention, so only *genuinely* illegible handwriting should
  produce a `review` status.
- **"Leave out repeat-offense counters like (2nd)/(3)."** Cosmetic cleanup
  requested partway through, so `Crime` reads as `"Burglary and Larceny"`
  rather than `"Burglary(2) and Larceny(1)"`.

### Writing to Excel (`excel_sheet.py`)

Both workbook scripts drive Excel live via `xlwings`/AppleScript rather than
writing a file on disk that you'd have to reopen. xlwings is only imported
when a workbook is actually opened, so the export and the tests never load
it. Apart from opening, every helper works on anything with xlwings' range
API (the tests pass an in-memory fake).

- `get_or_open_workbook()` looks for the workbook already open in Excel (by
  full path) and attaches to it; if it's not open, it opens it.
- Before anything else, `open_workbook_with_backup()` **saves the live
  workbook to disk, then backs it up**
  (`backups/…_backup_<timestamp>.xlsx`) — saving first matters because your
  workbook can have unsaved edits sitting only in Excel's memory, and a
  file-level copy would otherwise miss them.
- `find_append_row()` finds where to start appending: the first row below
  the last row with **anything in any named column**. (It used to look only
  at Crime, so a final record with a blank Crime looked like free space and
  could be overwritten.) Excel's own "used range" is not the answer on this
  sheet, because a Google Sheets export artifact inflates it with
  thousands of blank but formatted rows. It is only used as an upper limit
  on how far down to read.
- Right before each page is written, `occupied_cells()` re-reads the exact
  destination rows. If any named cell there is filled (for example someone
  typed below the data while the run was going), nothing is written and the
  run stops.
- Every cell write goes through `set_cell()`, a one-line wrapper — nothing
  fancier than direct `sheet.range((row, col)).value = ...` calls.

### Progress tracking / resume / dedup (`common.py`)

`common.py` also holds what every entry point shares: config loading,
`--limit`/`--only`/`--config` handling, finding images in natural number
order, the usage-limit stop message, and `configure_stdout()`. That last one
line-buffers output so progress shows live even when redirected to a log.
It runs from each `main()`, not at import.

`progress.json` (crime pipeline) and `progress_complexion.json` (complexion
pipeline) record what has been **written to the workbook** — not what has
been read (that's the field cache, section 6). For every image, one entry
records its outcome:

```json
"53.jpg": {
  "status": "done",
  "rows_written": 21,
  "excel_rows": [484, 504],
  "flagged": 1,
  "timestamp": "2026-09-15T22:08:00"
}
```

- Anything already `"done"` is skipped on the next run — this is what makes
  `./run_batch.sh` safe to just re-run after adding new images, after a
  crash, or after a subscription-limit stop. A page that's *read* (done in
  the field cache) but not yet *written* is still processed: it's written
  from the saved reading without calling Claude. A finished reading never
  causes an unfinished workbook write to be skipped.
- Before reading an image, it is marked `"in_progress"` and the file is
  saved immediately. Cells are only written after a *complete* successful
  extraction, but a crash *during* the writes can still leave a page half
  written.
  - Crime pipeline: a leftover `"in_progress"` triggers the "left
    in-progress by a previous run — continue anyway? [y/N]" prompt. Check
    the rows at the end of the sheet first. A half-written page is *not*
    overwritten (the append position goes below it), so continuing without
    cleaning up would add that page a second time.
  - Complexion pipeline: resumes on its own and safely (see section 3).
- On a genuine subscription/rate-limit hit, the run stops immediately,
  prints the CLI's own reset-time message, and leaves everything already
  written intact.

---

## 2. `process_reports.py` — the offence/parish/residence pipeline

This is the simpler of the two: **append-only.** For each new image, in
filename order:

1. Take its offence/parish/residence from the field cache if all three are
   done for this exact image file; otherwise send it to Claude with
   `EXTRACTION_SCHEMA` (`row_number`, `crime`, `parish`, `home_address`,
   `status`, `notes` per row), check the reading (rows numbered 1..N, no
   empty reading), and save it to the cache before touching the workbook.
   The Crime column is the cache's `offence` field and Home Address is
   `residence`; the one row-level status/note is kept on all three fields.
2. Write each row into the next available spreadsheet rows, filling Crime,
   Parish, Home Address, File Name (the source image, for traceability), and
   Status Notes (`"OK"` or `"REVIEW: <reason>"`).
3. Record the exact Excel row range used (`excel_rows: [start, end]`) and row
   count (`rows_written`) in `progress.json`. The complexion pipeline uses
   this record to find the page again, and checks it against the File Name
   column before every write (see section 3).

`--limit N` processes only the first N not-yet-done images — useful for
validating a fix before letting it run over the whole folder.

---

## 3. `process_complexion.py` — the Race-column pipeline

This one is trickier because it has to fill in *existing* rows correctly,
not just append. It reuses `call_claude_vision` with a different schema
(`row_number`, `complexion`, `status`, `notes`) and a different prompt, but
the real design is in how it decides *where* to write:

### Pairing by filename number, not by order

Each ledger page's two photographed halves are numbered consecutively — the
complexion half is always **crime-page-number minus 1** (`74.jpg` pairs with
`75.jpg`). The script computes this directly from the filename
(`extract_number()` pulls the first integer out of the stem) and looks up
`75.jpg`'s recorded `excel_rows`/`rows_written` from `progress.json`.

This was a deliberate rewrite — the original version paired the *Nth
not-yet-paired complexion image* with the *Nth crime image*, in whatever
order they happened to be processed. That's fragile: any manual correction
to one page's row count/position (which came up more than once) drifted
every pairing after it. Number-based lookup has no such dependency — images
can be dropped in and processed in any order, out of sequence, with gaps,
and each one still finds its own correct partner independently.

### Never write without confirmed alignment

1. **The partner page must exist and be `"done"`** in the crime pipeline's
   `progress.json`. If not (e.g. `76.jpg`'s partner `77.jpg` hasn't been
   processed yet), that one image is skipped for this run, left untouched in
   `progress_complexion.json`, and retried next time. It does **not** block
   later images in the same run.
2. **The recorded rows must still be that page's rows** (`verify_alignment()`).
   Every row in `excel_rows` must have the partner's filename in File Name,
   the range must be exactly `rows_written` long, and the rows just above and
   below must *not* carry that filename. This runs *before* the image is sent
   to Claude, so a misaligned page costs no usage. It runs again right before
   writing, because the workbook is live and the extraction takes minutes.
   If it fails, the run stops and says where the File Name column shows that
   page now and what to change in `progress.json`. It never picks a new
   location on its own.
3. **The extracted row count must exactly equal the recorded row count.** A
   mismatch (e.g. 21 vs. 22) stops the run without writing that page.
4. **Existing Race values are compared, not just detected**
   (`plan_race_writes()`). For each row: blank → filled; same value already
   there (ignoring case and spacing) → kept; reading came back blank
   (illegible) → existing value kept; **different value** → conflict. Any
   conflict stops the run *before anything on that page is written* and
   lists each row, the sheet's value and the image's value. Fix or clear
   those cells and re-run, or mark the image done in
   `progress_complexion.json` if the sheet is already right.

### Resuming without re-reading images

Once a page has been read and its row count matches the partner page, the
reading is saved *before* any cell is written: to the field cache as the
`race` field (tied to that exact image file), and, as before, to the page's
`progress_complexion.json` entry (`"extracted"`). A re-run after a crash, a
conflict, or a misalignment reuses it instead of calling Claude again: the
field cache first, then an `"extracted"` copy for the same partner page.
A race reading made by the complexion export is reused the same way. A
conflict or misalignment is about the *workbook*; the reading itself stays
done. A crash halfway
through a page is then finished safely: rows already written agree with the
saved reading and are kept, and the rest are filled in. The "left in
progress, continue anyway?" prompt is gone from this script for that reason.

To force a fresh reading, delete the image's entry here *and* set its `race`
status to `"pending"` in the field cache. A fresh reading whose count doesn't
match the partner page is not cached (its `race` goes to `error`), because
re-reading is how that gets fixed.

Entry statuses: `done`; `in_progress` (reading saved, writes may be
partial); `conflict` (with a `conflicts` list); `misaligned` (with the
explanation); `error`; `pending` (stopped by a usage limit). Older entries
marked `skipped`, which used to be re-read on every run, are now resolved
once: compared, finished where they agree, and stopped on a conflict.

### Status Notes get appended to, never overwritten

If a complexion value is uncertain, its reviewer note is *appended* to
whatever's already in that row's Status Notes cell (which may already say
`"OK"` or carry a note from the crime pass) rather than replacing it — so a
row flagged for one reason doesn't silently lose an earlier flag for another
reason. An `"OK"` cell becomes `"REVIEW: complexion uncertain"`; an existing
`"REVIEW: ..."` cell becomes `"REVIEW: ...; complexion: ..."`.

---

## 4. What a "mismatch" or manual fix actually means

`process_complexion.py` no longer trusts `progress.json`'s row records
blindly: it checks them against the File Name column. When they don't
match — usually because rows were deleted, inserted, moved, or sorted
directly in Excel, or because an original extraction had a bug — it stops
and lets a human confirm, rather than write into what might be the wrong
rows. The stop message shows where that page's rows are now. Rows that have
no File Name (the hand-entered rows near the top of the sheet) can't be
confirmed, so they always stop.
This came up for real several times while building this out, and the fix
pattern was always the same:

1. Look at the actual scanned image directly to establish ground truth.
2. Compare against what's live in the sheet, row by row, at the boundary in
   question.
3. Either patch `progress.json`'s row numbers (if nothing physically moved,
   just the bookkeeping was wrong) or re-run the extraction fresh and
   overwrite the affected rows in place (if the original extraction itself
   was wrong) — while leaving every *other* tracked image's rows untouched
   whenever possible, to avoid a small fix cascading into a large one.

If you ever manually cut/paste or delete rows directly in Excel, the same
principle applies: tell me exactly what moved, and I'll reconcile
`progress.json`/`progress_complexion.json` to match reality rather than
assume anything.

Known gap: the check works page by page. If the rows *within* one page were
reordered among themselves (e.g. sorted by Name inside the page's block),
every row still says the right filename and it can't be detected.

---

## 5. Source layout (checked against the scans)

Each opened ledger page is photographed as two images with consecutive
numbers. The page number is printed at the top of both (e.g. 48, 123).

| Image | Folder | Printed columns (fields this project tracks in bold) |
|---|---|---|
| even, e.g. `100.jpg`: **left half** | `images/` | Registered No., **Name**, **Age**, Height, Weight, **Complexion** (→ `race`), Eyes, Hair, Marks on Person, Marital Relations, Use of Tobacco, Education, Able to Read/Write, Years at School, **Birthplace**, Birthplace of Father |
| odd, e.g. `101.jpg`: **right half** | `images/` | Birthplace of Mother, **Occupation**, **Time of Conviction**, **Offence**, Term of Imprisonment, **Parish**, **Residence**, Terms Served, **When Received**, Expiration of Sentence, Remarks |

**"Time of Conviction"** is the column with that printed heading. In this
register it holds a date written by the clerk (e.g. "June 18/1913", often
dittoed). It is transcribed as written. It is *not* "Term of Imprisonment"
(the sentence length, e.g. "5 years"), and no date is ever calculated or
borrowed from When Received or Expiration of Sentence. When Received is
often blank or dittoed on a page, so it isn't used to count rows.

Each new export's fields sit on a single half, so no export needs
cross-page pairing. Only the complexion pipeline pairs halves (by number,
section 3).

## 6. The field cache (`field_cache.json`, `field_tracker.py`)

### What's tracked

One record per source image, keyed by the image's **full resolved path**
(so two folders can both contain a `100.jpg`), with a **SHA-256 of its
contents**. Each of ten fields has its own status: `name`, `age`, `race`,
`occupation`, `time_of_conviction`, `offence`, `parish`, `residence`,
`birthplace`, `when_received`.

| Status | Meaning |
|---|---|
| `pending` | not read yet |
| `in_progress` | a reading started and didn't finish (treated like pending) |
| `done` | read, checked, and **saved to this file**. It does *not* mean a person has verified the transcription. |
| `error` | the last attempt failed; `message` says why (a rejected reading may be kept as `rejected_reading`, for evidence only) |
| `not_on_page` | the column isn't printed on this half of the ledger, so it's never read and never shown as blank values |

A done field stores one entry per person-row, in page order:
`{"row", "value", "status": "ok"|"review", "note"}`. Ages and dates are kept
as the written text. A value can be `""`. With status `ok` that means the
cell is blank in the register; with status `review` it means illegible.
Either way the row is accounted for, and review flags and notes are kept
and carried into every export (yellow cells, Notes column).

### Rules every command follows

- It reads only the fields it was asked for that aren't done. All done →
  no Claude call. Race being done never blocks age or birthplace, and if age
  is done the age/birthplace export reads birthplace alone.
- It marks done only the fields it actually read; other fields are
  untouched. A failed field can be retried without disturbing done ones.
- A reading is accepted only if it has rows, they're numbered 1..N in
  order, and every requested field is present with a valid status.
  Anything else is an `error`, never an empty success.
- Before saving a new field, its row count must equal the count of fields
  already done for that image. If not, nothing is saved, the run stops (or,
  for the crime pipeline, moves on) and says which counts disagree.
  **Matching row counts don't prove person-level alignment**: two readings
  can both find 21 rows and still disagree about where one person's entry
  ends. It catches split and merged rows, not every misreading.
- The reading is saved (atomically and flushed to disk) before any
  workbook or export is written.

### When an image changes

Every run re-hashes the images it looks at. If a file's contents changed
since its fields were read (a re-photographed scan under the same name), its
old fields move to that record's `"superseded"` list (kept, never reused),
every field goes back to `pending`, and the image drops out of the exports
until it's read again. Workbook rows already written for it are not changed
automatically. Check them by hand.

### Re-reading a done field on purpose

Set that field's `"status"` to `"pending"` in `field_cache.json` (and for the
complexion pipeline, also delete the page's `progress_complexion.json`
entry). Moving or renaming the images folder makes every image look new.

## 7. The per-field exports (`field_export.py`)

`./run_age_birthplace_export.sh` and `./run_conviction_export.sh` work in
two separate steps:

1. **Extract:** for each selected image, read only the missing fields, check
   the reading, and save it to the cache.
2. **Output:** rebuild the whole export workbook from the cache (every image
   in the folder whose requested fields are all done), ordered by image and
   then row, saved to a temp file and swapped in.

Because the output is rebuilt from the cache every time:

- a new `--out` path is filled entirely from saved readings, with no Claude
  calls;
- if saving the export fails after a successful reading, the next run reuses
  the reading and just retries the save (the previous export stays intact
  meanwhile);
- `--only` runs in any order, retries, and re-runs can't duplicate or
  reorder rows.

Columns: Image, Row Number, the fields, Status (`review` if any field in
that row is uncertain, otherwise `ok`), and Notes (`Age: faint; Birthplace:
torn`). Uncertain cells are yellow. Neither export ever writes to the main
workbook.

`./run_complexion_export.sh` follows the same rules with its old two-column
layout, which is unchanged. Rows already in an existing
`complexion_export.xlsx` for images the cache doesn't know yet are kept as
they are, and those images are not re-read.

## 8. The new workbook (`./run_new_workbook.sh`)

Builds a fresh workbook so you don't have to keep working in the old one
(whose rows drifted away from `progress.json`). The old workbook is never
opened.

- **Columns, left to right:** Name, Age, Race, Occupation, Time of
  Conviction, Offence, Parish, Residence, Birthplace, When Received, then
  Status, Notes, Left Image, Right Image, Row.
- **One row per person:** each left half N is joined to right half N+1.
  A page is included as soon as one half has been read. When both halves
  are read, their row counts must agree, or the page is left out until
  someone looks at it. When only one half is read (or the page has only
  one scan), its rows come from that half alone: the other half's columns
  are blank and grey, Status is `incomplete`, and Notes says "right half
  not read yet (rows not checked against it)" or "no left scan for this
  page". Two images with the same page number (e.g. `91.jpg` and
  `91_copy.jpg`) are never guessed between.
- **Uses saved readings only by default (no Claude calls).** Fields not read
  yet are left blank, grey, and listed in Notes ("not read yet: Age, …"),
  with Status `incomplete`, so a missing value never looks like a blank in
  the register. Uncertain cells are yellow, as in the exports.
- **A second sheet, "Pages",** lists every page and why it was or wasn't
  included (not read yet, counts disagree, no partner image, …).
- `--read-missing` first reads whichever of the ten fields aren't saved yet
  (each half's missing fields in one call per image, same checks and error
  policy as the exports), then builds. `--only` / `--limit` choose what to
  read. `--out NAME.xlsx` picks the file; rebuild as often as you like.

Name, Race, Offence, Parish and Residence can be read here with the same
rules as the original prompts (e.g. offences without "(2nd)" counters), so a
new workbook never depends on the old one. The original crime and complexion
prompts are unchanged.

## 9. The web interface (`./run_web.sh`)

Opens `http://127.0.0.1:8765` in your browser. Tabs:

- **Overview:** the pipeline as four steps (scans → read with Claude →
  field cache → outputs) with live counts, progress per field, and a
  "Needs you" list (errors, interrupted or conflicting workbook writes,
  pages whose halves disagree) in plain language.
- **Pages:** every ledger page as a row and every field as a colored square
  (green saved, amber saved with a cell to check, red error, grey not read,
  hatched no image), plus whether the old workbook was written. Click a
  square to see exactly what was read, row by row, with notes.
- **Run:** three steps.
  1. **Columns to read:** a checkbox per column, grouped by half (left
     pages: Name, Age, Race, Birthplace; right pages: the rest), each with
     how many pages already have it saved. Quick picks: All, Not finished,
     Clear.
  2. **Scans:** one box per ledger page (`90 + 91`). Click to pick,
     shift-click to pick a whole stretch, or use Choose in Finder…, a
     number range, All, or Not finished. A dot shows whether the ticked
     columns are read on that page (green all, amber some, grey none).
  3. **Run:** says exactly what will be read and how many scans that is,
     then the button. It runs `./run_new_workbook.sh --read-missing --fields
     ... --images ...`: only the ticked columns on the picked scans, never
     a column that's already saved, left pages first, then right pages,
     each in number order. Afterwards the new workbook is rebuilt from
     everything saved (the old convict workbook is never touched).

  The older commands (old-workbook pipelines, separate exports, build from
  saved readings only) are under "Other commands" at the bottom, as before.
  The output shows live; Stop works like Ctrl+C.
- **Cards:** the single-page convict cards (section 15): tiles, a box per
  card scan to pick, Read / Rebuild workbook only, live output, and a grid
  of every card and field (click a square for what was read).
- **Migrate:** the migration preview as tiles and a list; Apply asks you to
  confirm that the workbook is saved.
- **How it works:** the steps, where each field sits on the page, and what
  the colors mean.

It changes nothing about the process: buttons run the same launchers,
against the same config files, one at a time. The crime pipeline's "left in
progress, continue anyway?" question is never answered for you. The page
lists the interrupted images and requires you to tick a confirmation. The
page is only reachable from this computer (it listens on 127.0.0.1, refuses
other host names, and every request needs a random token embedded in the
page). Status reflects the files as of the last command; changed scans are
detected when a command runs.

## 10. Migrating to the field cache

The old progress files record whether a page was *written*, mostly as row
ranges and counts with no values, so they can't be turned into readings
directly. `./run_tracking_migration.sh` carries over only results that can
be tied to a specific image:

| Field(s) | Taken from | Only when |
|---|---|---|
| offence, parish, residence | the main workbook's Crime / Parish / Home Address cells (review flags from Status Notes, minus the complexion pipeline's notes) | `progress.json` says done, the image file exists, and its File Name rows are one block with exactly the recorded count |
| race | `complexion_export.xlsx` (highlighted → `review`) | the image file exists and its rows are one contiguous block |
| race | `"extracted"` readings left in `progress_complexion.json` | the image file exists, and the export doesn't disagree |

It never uses the workbook's Race column, because those rows can't be tied
to images reliably. It never maps a field an old workflow didn't handle
(age, birthplace, occupation, time of conviction, when received, and name
stay pending). Everything it can't carry over is listed with the missing
evidence. Nothing is re-read automatically for workbook pages already
marked done, and nothing is appended twice.

Procedure:

1. Save the workbook in Excel (the migration reads the file on disk).
2. `./run_tracking_migration.sh`: preview only, writes nothing.
3. Read the "needs reconciliation" list. Fix what you want to (e.g. File
   Name for hand-entered rows) and preview again.
4. `./run_tracking_migration.sh --apply`: writes `field_cache.json`, backing
   up any existing one to `backups/` first. Fields already done in the cache
   are never overwritten.

It only *reads* `progress.json`, `progress_complexion.json`, the workbook, and
the exports, so they stay exactly as they were. To undo, delete (or restore
from `backups/`) `field_cache.json`.

## 11. Recovery at a glance

| What happened | What the next run does |
|---|---|
| Usage limit mid-run | stops; fields being read go back to `pending`; re-run the same command later |
| Crash or Ctrl+C while reading | that image's fields stay `in_progress` and are read again |
| Crash after the reading was saved, before the workbook write (crime) | y/N prompt; after you check the sheet, the page is written from the cache, no new reading |
| Crash part-way through Race writes (complexion) | finishes the page from the saved reading; agreeing cells kept |
| Export save failed | rebuilds the export from the cache; no new reading |
| A field's reading was malformed or the CLI failed | that field is `error`; other fields of the image are untouched; it's retried next run |
| Row counts disagree between fields of one image | nothing saved for the new field; stop and check the page |
| Scan replaced under the same name | old readings set aside; image re-read |

---

## 12. File map

```
histpun reader/
  run_batch.sh                    one command: crime/parish/address pipeline
  run_complexion_batch.sh         one command: complexion pipeline
  run_complexion_export.sh        complexion readings to complexion_export.xlsx (no workbook)
  run_age_birthplace_export.sh    age/birthplace to age_birthplace_export.xlsx (no workbook)
  run_conviction_export.sh        occupation/time of conviction/when received to conviction_export.xlsx
  run_tracking_migration.sh       preview (or --apply) the move to field_cache.json
  run_new_workbook.sh             build a NEW workbook from saved readings (convict_records_new.xlsx)
  run_web.sh                      the local web interface
  run_cards.sh                    single-page cards: read (--read-missing) and build card_records.xlsx
  card_cache.json                 what has been READ from each card (not in git)
  web/                            the web page (index.html, app.css, app.js; no outside libraries)
  field_cache.json                what has been READ, per image and per field (not in git)
  progress.json                   crime pipeline: what's been WRITTEN to the workbook (+ row ranges)
  progress_complexion.json        complexion pipeline: what's been WRITTEN to the workbook
  backups/                        timestamped workbook backups, made before every run
  scripts/
    process_reports.py            entry point: crime pipeline (append pages)
    process_complexion.py         entry point: complexion pipeline (+ its alignment/recovery rules)
    export_complexion.py          entry point: standalone Image/Complexion export
    export_age_birthplace.py      entry point: Age/Birthplace export
    export_conviction.py          entry point: Occupation/Time of Conviction/When Received export
    migrate_tracking.py           entry point: one-time migration into the field cache (preview / --apply)
    build_workbook.py             entry point: the new workbook
    read_cards.py                 entry point: single-page cards (read + build card_records.xlsx)
    card_workbook.py              the card workbook's columns, Birth Year estimate, and writer
    web_app.py                    entry point: local web server for the interface
    field_tracker.py              the per-image, per-field cache: identity, statuses, alignment, validation
    field_export.py               engine for the per-field exports and the new workbook; atomic saves
    claude_cli.py                 image downscaling + the streaming `claude -p` call
    prompts.py                    the two schemas and prompts
    excel_sheet.py                worksheet helpers; xlwings loaded only when opening a workbook
    common.py                     config, stdout, image selection, progress files, backups
    config.json                   paths for the crime pipeline
    config_complexion.json        paths for the complexion pipeline
    config_cards.json             card scans folder (../cards) and card_cache.json
    .resize_cache/                downscaled images, cached across runs
  tests/                          regression tests (fake worksheet + fake CLI; no Excel, no Claude)
  .venv/                          isolated Python environment (xlwings, openpyxl, Pillow)
```

## 13. Tests

```
.venv/bin/python -m unittest discover -s tests
```

These tests use an in-memory stand-in for the worksheet (`tests/fake_sheet.py`),
temporary folders, and tiny Python processes standing in for the `claude`
CLI. They never open Excel, read the real workbook, images, or progress
files, or use any Claude usage. They take about 10 seconds.

| File | Covers |
|---|---|
| `test_append_position.py` | where the crime pipeline appends; occupied-destination check |
| `test_complexion.py` | alignment checks, conflicts, cached readings, crash recovery |
| `test_cli_stream.py` | the whole-call deadline, stderr draining, child cleanup, Ctrl+C |
| `test_orchestration.py` | the crime and export loops: error handling, write → save → done order |
| `test_boundaries.py` | no xlwings or stdout changes at import, no script importing a script, `--help` on every launcher |
| `test_field_tracking.py` | the new exports: partial/complete reuse, zero-call runs, new `--out` and failed saves from the cache, changed and duplicate-named images, row-count disagreements, malformed readings |
| `test_tracking_integration.py` | crime, complexion, and complexion export on the cache: reuse, interrupted writes, conflicts, malformed readings, legacy export rows |
| `test_migration.py` | migration planning and `--apply` on fixture files; legacy files left byte-identical |
| `test_cards.py` | the card layout in the tracker, the card prompt, skipping card backs, one-row rule, reuse, columns, Birth Year, grey/yellow cells, the Cards tab's API and commands |
| `test_new_workbook_and_web.py` | new-workbook pairing, columns, grey/yellow cells, no-Claude default, `--read-missing`; the web app's token/host checks, command validation, configs passed through, live output, Stop, the y/N confirmation |

## 14. Histpun Checker (separate companion tool)

`./run_checker.sh` audits a transcription spreadsheet against the scans and
colors cells BLUE / YELLOW / RED in a copy, with an audit report. It reuses
`claude_cli.py`, `common.py` and the image hashing from `field_tracker.py`,
but none of the Reader's readings, caches, progress files, row mappings or
prompts. Its cache is `checker_cache/`. Its web page, `./run_checker_web.sh`
(http://127.0.0.1:8766), works like this one, with a Login tab for checking
or fixing the `claude` sign-in. It skips cells that are already blue, and
blank cells. See `CHECKER.md`.

`claude_cli.py` gained optional arguments for it (`model`, `effort`, extra
folders, and `call_claude_structured()` for multi-image prompts). With the
defaults the Reader's command is exactly as before.

## 15. Single-page convict cards (`./run_cards.sh`, Cards tab)

A second kind of record: the printed "LOUISIANA STATE PENITENTIARY" card,
**one prisoner per card, one scan per card** (no halves, no pairing). Cards
are kept apart from the ledger: scans in `Histpun/cards/`, readings in
`card_cache.json`, output in `card_records.xlsx`. The ledger's field cache,
the old workbook and the new workbook are never opened.

The same rules as the ledger apply (section 6): only fields not saved yet
are read, all of one card's missing fields in one Claude call; a reading is
checked and saved before any output; a replaced scan is set aside and read
again; a failed card is skipped, two failures in a row stop the run; a usage
limit or a signed-out `claude` CLI stops cleanly at the first card (sign in
again with `claude auth login`). Two extra checks:

- **Is it a card front?** Every reading first says whether the scan is the
  front of a card. Some scans are a card's **back**: mostly blank, maybe a
  few handwritten dates or "Reported", with the front's print showing through
  mirrored. Those (and anything else that isn't a card front) are marked
  `skipped` in `card_cache.json` with Claude's reason, left out of the
  workbook (the "Cards" sheet says `skipped: ...`), and **never sent again**.
  That one look costs one call. A skipped scan doesn't count toward "two
  failures in a row". If one was skipped by mistake, set its fields'
  `"status"` back to `"pending"` and read it again.
- **A front must come back as exactly one row** (one person), or nothing is
  saved.

| Column | Taken from on the card |
|---|---|
| Name | the Name line at the top right (not the race abbreviation after it; an alias is added as "alias ...") |
| Age | Age |
| Birth Year (Estimated) | **not read**: Imprisonment Year minus Age, only when both are plain numbers; yellow if either is uncertain |
| Birthplace | Nativity (not Birthplace of Father/Mother) |
| Race | Race (not Complexion) |
| Imprisonment Day / Month / Year | Date Received only (day as digits, month as its full name, year as four digits) -- never Date of Conviction or an Expiration date |
| Conviction Day / Month / Year | Date of Conviction only, written the same way |
| Parish | Parish |
| Home Address | Home Address (not Address of Relative or Friend) |
| Crime | Crime, without "(2nd)"-style counters |
| Sentence | Term; a minimum/maximum term is written as a range ("12 MONTHS MINIMUM 18 MONTHS MAXIMUM" -> "12-18 months", "15 MONTHS MINIMUM 3 YEARS MAXIMUM" -> "15 months-3 years") |
| Discharge Year | the year of the discharge note (e.g. "Discharged October 18 1933"); blank if there's none. Never an Expiration date. A parole, pardon, reprieve or commutation counts (the first time he left); only a hard-to-read year, or a death, escape or transfer, is `review` |
| Occupation | often unlabeled, typed at the foot of the Description and Marks box |

Then **Picture** (the scan's file name, e.g. `21399.jpg`) and **Notes**. A
cell is yellow, with a short note (first clause, at most 80 characters), only
when Claude was unsure of it; a Birth Year that couldn't be worked out (e.g.
age "19 1/2") is yellow too. Fields not read yet are grey with no note. A
"Cards" sheet lists every scan and why it is or isn't included (not read yet,
error, skipped). Event Place and Sex aren't columns.

When a card field is added or dropped, cards already read pick it up on their
own: the new field is read on the next `--read-missing` run (only that field,
one call per card; scans skipped as backs stay skipped), and a dropped
field's saved reading is kept under `retired_fields` in `card_cache.json`.

Text typed in capitals is written with normal capitals ("WEST CARROLL" ->
"West Carroll", "ASSAULT WITH INTENT TO RAPE" -> "Assault with Intent to
Rape"; initials like "U.S." and Roman numerals stay). Both tidy-ups happen
when the workbook is built (`card_workbook.card_value`): `card_cache.json`
keeps the text exactly as typed, so a rebuild applies them to cards already
read, with no new Claude calls.

```
./run_cards.sh                              # build from saved readings (no Claude)
./run_cards.sh --read-missing               # read every card not fully read, then build
./run_cards.sh --read-missing --images 1.jpg,2.jpg
```

To re-read one field of a card, set its `"status"` to `"pending"` in
`card_cache.json`.
