# Geotagged Photo Checker

Checks training photos taken with the **GPS Map Camera** app against the learner
records in `DA_Format_FY26-27.xlsx`. For each photo it reads the printed stamp
(place, PIN, plus code, latitude/longitude, weekday, date, time), counts the
people in the photo, and reports **PASS / FLAG / FAIL** with a plain-English
reason for each check:

| Check     | What it compares                                                              |
|-----------|-------------------------------------------------------------------------------|
| Date      | Stamp date vs the batch's *Date of Training*                                  |
| Location  | Stamp PIN code vs the batch's *PIN Code*                                      |
| Distance  | Stamp lat/long vs the nearest post office of the batch's PIN (India Post directory, local file) |
| Weekday   | Weekday printed on the stamp vs the real weekday of the printed date          |
| Plus code | Plus code printed on the stamp (e.g. `V3C5+7R3`) decoded and compared with the printed lat/long |
| Time      | Stamp time is within allowed training hours (default 07:00–20:00)             |
| EXIF      | Phone's EXIF (capture time, GPS, time zone, camera/software) vs the printed stamp. FLAG only; NOT_RUN when the photo has no EXIF (e.g. sent via WhatsApp) |
| Duplicate | Each photo vs a persistent index of every photo checked before (this run and earlier runs): identical files, resized/recompressed copies, cropped copies |
| Headcount | People counted in the photo vs learners + trainers in the records             |

Weekday, plus code, time and EXIF are **tamper checks**. Someone who edits the date
or location text on a stamp rarely keeps all of these consistent.

Every stamp-based reason says which of two situations applies:

- **No stamp found:** no GPS Map Camera stamp on the photo at all.
- **Stamp unreadable:** a stamp is there, but a field couldn't be read. The report's
  *Stamp status* column shows `read`, `unreadable` or `not found`.

Everything runs on your computer and no photos or data are sent anywhere:

- **OCR:** RapidOCR. Its models ship inside the pip package.
- **Face detector:** YuNet (MIT licence), run by OpenCV.
- **Person detector:** YOLOX-L (Apache-2.0 licence), run by ONNX Runtime.

The two headcount models are downloaded once, as files, by `download_models.py`.
No AGPL or non-commercial models are used.

## Data-handling rule

Photos, learner records (Excel), reports and annotated images contain real people's data:
faces (many of them children), names, phone numbers and locations.

- **Never commit them.** `.gitignore` excludes `real data/`, `samples/`, `reports/`, `data/`,
  `tests/data/`, `cache/` (downloaded photos), `work/` (derived files), `index/` (duplicate
  fingerprints), `models/`, `.venv/`, and every image, PDF and spreadsheet file anywhere. The
  repository holds only code, config and documentation.
- **Never send them to a cloud service** (OCR, AI, or file sharing) as part of a check. Every
  step here runs on this computer. The tool never downloads from photo links.
- **Never show personal details in messages or logs.** Console output shows only file names,
  counts and check results. Never show full links, file or link IDs, GPS coordinates, names or
  phone numbers. Exact values go only into files inside gitignored folders (the Excel reports,
  `work/`, `index/`).
- **Before committing, check `git status`.** If a photo, PDF or spreadsheet shows up, stop and
  fix `.gitignore` first.
- `ground_truth.csv` is committed. It holds only file names, counts and short notes, with no
  names or images.

## Setup (once)

Needs Python 3.10+ (tested on 3.14, Windows 11). No admin rights or other installers.

```powershell
cd "C:\Users\Krishna Sharma\Desktop\Validation"
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python download_models.py      # ~560 MB into models\, checksums verified
```

The male/female split needs one more, one-time step: converting its model to ONNX. That needs
PyTorch, so it runs in a throwaway environment; the steps are at the top of
`export_gender_model.py`. To skip the split, set `checks.headcount.gender.enabled: false`.

### PIN code directory (for the distance check)

The distance check uses India Post's PIN code directory with latitude/longitude, published
by the Department of Posts on data.gov.in. The checker can't download it for you, because
data.gov.in blocks automated downloads.

1. Go to <https://www.data.gov.in> and search for **"All India Pincode Directory"**
   (Ministry of Communications, Department of Posts).
2. Pick the resource that includes **latitude and longitude**, and download it as **CSV**.
   The site may ask for your name and purpose.
3. Save it as `data\pincode_directory.csv`, or set `paths.pin_directory` in `config.yaml`.

The file is read locally on every run; nothing is looked up online. Column names are matched
loosely (`pincode`, `officename`, `latitude`, `longitude`). If they don't match, the error
lists the columns it found. Without the file, the distance check is FLAG ("PIN directory not
loaded") and plus codes are decoded using the printed lat/long instead.

## Run

1. Put the photos in `samples\`, or point `paths.photos_dir` in `config.yaml` (or
   `--photos-dir`) at another folder. This can be a **OneDrive-synced SharePoint folder**: sync
   it with the OneDrive app, then use its local path. The tool only reads local files; it
   never downloads from links.
2. Make a manifest template listing every photo:
   ```powershell
   python check_photos.py --make-manifest
   ```
   Save `manifest_template.csv` as `manifest.csv` and fill in `batch_number` for each photo.
3. Run the checks:
   ```powershell
   python check_photos.py --manifest manifest.csv
   ```
   Takes about 6–9 seconds per photo on this laptop (see *Speed* below). Outputs:
   - `reports\photo_check_<date>_<time>.xlsx` (use `--out name.xlsx` to choose the name;
     a bare name is saved in `reports\`)
   - `reports\annotated\<report name>\<photo>_annotated.jpg`: one per photo

Other options: `--photos-dir`, `--records`, `--pin-directory`, `--index` and `--config`
override the paths in `config.yaml`.

### EXIF cross-check: how it works

Photos straight from the phone carry EXIF written by the camera. Each check below FLAGs (never
FAILs), and every threshold is under `checks.exif` in the config:

| Check | FLAG when |
|---|---|
| Capture time | Differs from the stamp's date/time by more than `max_time_diff_minutes` (2) |
| GPS | More than `max_gps_distance_m` (100 m) from the stamp's lat/long |
| Time zone | EXIF offset differs from the stamp's `GMT +05:30` |
| Editing software | EXIF names an editor from `editor_keywords` (Snapseed, PicsArt, Photoshop…) |
| App marker | EXIF exists but doesn't mention *GPS Map Camera* (`require_app_marker`) |

Photos forwarded via WhatsApp lose their EXIF, so **no EXIF = NOT_RUN** (grey), not a FLAG.

### Duplicate index: how it works

Every photo checked is remembered in `index/photo_index.sqlite`. This stores only
fingerprints, never the photo:
- file hash and perceptual hash;
- about 1,000 ORB feature points;
- file name, batch, photo date, and the date it was checked.

A new photo is compared with the index in four steps:

1. **Exact file-hash lookup.**
2. **Perceptual-hash search** over every stored photo, which catches resized or recompressed
   copies.
3. **Feature voting.** The photo's strongest feature points are looked up in a fast
   nearest-neighbour index of every stored photo's points. Only the few photos with the most
   "votes" become candidates, which is what catches crops.
4. **Detailed matching** (RANSAC) on those candidates only.

The reason names the earlier photo, for example: *"Exact copy (identical file) of
class-photo.jpg from batch B-12, photo date 09/09/2026, checked on 03/11/2026"*.

Re-checking the same file for the same batch is recognised as a re-check, not a duplicate.
Deleting `index/photo_index.sqlite` starts the history afresh. Fingerprints come from real
people's photos, so `index/` is gitignored.

### Distance check: how it works

1. Look up the batch's PIN in the directory. A PIN usually covers several post offices (a
   sub office and its village branch offices), each with its own coordinates.
2. Clean up the offices' coordinates:
   - Rows with `NA` or out-of-India coordinates are skipped.
   - Rows with latitude and longitude swapped are fixed.
   - Offices more than `pin_outlier_km` (30 km) from the rest of their PIN are treated as data
     errors and ignored.
3. Measure from the photo's lat/long to the **nearest** remaining office.
4. Result (the check never FAILs, because PIN data is approximate):
   - **PASS:** within `max_distance_km` (10 km).
   - **FLAG:** further than that.
   - **FLAG:** the PIN isn't in the directory, none of its offices has coordinates, or its
     offices are spread wider than `pin_spread_flag_km` (25 km, so the location is unreliable).

**Plus codes** printed on the stamp are short codes, which only identify a spot within an area
of about 100 km. They are decoded around the **stamp PIN's** location (else the batch PIN's,
else the printed lat/long), then compared with the printed lat/long. Because the reference no
longer comes from the printed lat/long, an edited lat/long can't hide itself, including a shift
of exactly 1°.

## Counting a whole folder of photos

For photo folders with no records sheet (e.g. SharePoint `Photos/<month>/<school>/`): in
SharePoint select the folder, click **Download** (you get a ZIP), unzip it into `real data/`, then

```
.venv\Scripts\python count_folder.py --folder "real data/Photos August"
```

It writes `reports/folder_counts_<folder>_<time>.xlsx` (month folder, school folder, image name,
total, male, female, unknown, faces, persons, confidence, link to the boxed image) and an `.html`
page beside it to view the results. Both stay local. Avoid OneDrive "Add shortcut": the synced
placeholders stalled and froze File Explorer; the tool skips any photo OneDrive hasn't downloaded.

Re-runs are cheap: each counted photo is remembered in `work/folder_count_cache.jsonl` (counts and
box positions only, no images), keyed by the file's contents and the settings. Running a folder
again counts only new or changed photos (a renamed photo is still recognised), and an interrupted
run picks up where it stopped. Changing any headcount setting or model counts everything again.
Add `--recount` to ignore the cache.

## The report

- **Photos**: one row per photo, with:
  - the stamp fields read
  - headcount (combined), expected headcount, face count, person count, confidence
  - a link to the annotated image
  - each check's result and reason
  - the raw OCR text and file hashes
- **Batch Summary**: one row per batch, with:
  - learners, trainers, expected headcount
  - photos submitted and the headcount per photo
  - the worst result for each check
  - every problem listed
- **Run Info**: which files, models and thresholds were used.

Colours: green = PASS, yellow = FLAG (needs a human look), red = FAIL.

### Headcount: how it works

1. Detection runs on the whole photo. Afterwards, any box lying **more than 60%**
   (`exclude_overlap`) inside the stamp area or map thumbnail is ignored. People sitting partly
   behind the stamp are still counted. The stamp area is placed around the stamp text OCR
   finds, so it follows the stamp in cropped photos. Ignored boxes are drawn in thin grey.
2. **Face detector** counts faces (best for seated groups facing the camera).
3. **Person detector** counts bodies (catches people turned away or partly hidden). It runs on
   the whole photo and on four overlapping tiles, so small back-row people are found.
4. Faces and bodies are paired up. The **combined** count is all bodies, plus faces with no
   body. This is the number that gets compared.
5. Result. Headcount only ever gives **PASS or FLAG, never FAIL**, because counting is
   approximate. Every counted photo's row links to its annotated image; if that image
   couldn't be written, the cell says *ANNOTATED IMAGE MISSING*.
   - **FLAG:** the two detectors disagree by more than the tolerance. The tool doesn't pick
     one; it asks for a human count.
   - **PASS:** combined is within ±tolerance of expected.
   - **FLAG:** combined is outside ±tolerance of expected.
   - **Double-box fix** (`drop_nested_boxes`, off by default): tiling sometimes gives one
     front-row person a body box plus a separate head-and-shoulders box. When on, a
     "person only" box lying more than `nested_box_overlap` (70%) inside another person's box
     is dropped. Dropped boxes are drawn thin orange, marked "dup".
6. **Confidence:**
   - **High:** the detectors agree within tolerance.
   - **Medium:** they differ by up to 15%.
   - **Low:** they differ by more than that.

7. **Male / female split** (`gender`, on by default). Each counted person whose face was found
   gets the face crop classified as male or female. The model is a ViT trained on FairFace
   (Apache-2.0; FairFace includes Indian faces and ages 10–19). These people count as
   **unknown**, never guessed:
   - no face was found (seen from behind, hidden);
   - the face is smaller than `min_face_px`;
   - the model is less than `min_confidence` sure.

   The report shows Male / Female / Unknown (estimate), and they add up to the combined count.
   It is an appearance-based estimate for checking evidence, not a statement about anyone. It
   gives no PASS or FAIL of its own. `python evaluate_gender.py` measures it against the
   male and female counts in an Excel sheet.

**Annotated image:** each counted person has a numbered box, so a reviewer can check the count
at a glance. With the split on, each number has M, F or ? after it.

- Green box: body and face both found.
- Orange box: body only.
- Magenta box: face only.
- Thin cyan boxes: every face the face detector found.
- Header bar: the counts and the result.

**Expected headcount:** learner rows for the batch + distinct trainer names for the batch
(`add_trainers`).

## Settings (`config.yaml`)

All thresholds live here, not in code. The most useful ones:

| Setting | Meaning |
|---|---|
| `checks.date.tolerance_days` | 0 = dates must match exactly |
| `checks.weekday.mismatch_status` | FLAG (default) or FAIL |
| `checks.plus_code.max_distance_m` | Plus code vs lat/long limit. Genuine stamps were 25–34 m apart; an edited latitude was 11 km |
| `checks.time.earliest` / `latest` | Allowed photo hours |
| `checks.duplicates.*` | Duplicate sensitivity (see comments in file) |
| `checks.headcount.tolerance` | ±people allowed (default 3), both vs expected and between the two methods |
| `checks.headcount.tolerance_pct` | Optional, off by default. E.g. `10` allows ±10% of the reference count when that's more than `tolerance` |
| `checks.headcount.exclude_overlap` | Ignore detections lying more than this share (0.6) inside the stamp area |
| `checks.headcount.expected_from` | `learner_rows` (default) or `column` (*Number of Beneficiaries*, which currently holds fractions like 9.33) |
| `checks.headcount.add_trainers` | Add the batch's trainers to the expected count |
| `checks.headcount.face_min_size_frac` | Ignores tiny "faces" such as cartoon faces on posters |
| `checks.location.max_distance_km` | Distance check: max km from the nearest post office of the batch PIN |
| `checks.location.pin_outlier_km` / `pin_spread_flag_km` | How bad PIN directory data is handled (see above) |

## Measuring headcount accuracy

`ground_truth.csv` lists photos that someone has counted by hand:

```csv
photo_file,true_count,notes
Class-6-A-B_August-25-2026.jpeg,23,"14 girls + 9 boys, well lit"
```

`photo_file` is relative to `paths.photos_dir` (or an absolute path). Count **everyone
visible**, including trainers. Then run:

```powershell
python evaluate_headcount.py --ground-truth ground_truth.csv
```

This writes `reports\headcount_eval_<date>_<time>.xlsx`, with annotated images in
`reports\annotated\headcount_eval_<...>\`. The images' header bars show the true count and the
error.

- **Summary**, for the combined count *and* each detector alone:
  - % exact, % within ±tolerance
  - average error, bias (positive = over-counting), worst error
  - timing, including a projection for 1,000 photos
- **Worst misses**: the photos furthest off, with links to their annotated images. Start
  tuning there.
- **All photos**: every row.

**How to use it:**
- Hand-count a varied set of real photos and add them: dark rooms, big groups, people facing
  away, outdoor sessions. Aim for 50+ before trusting the percentages.
- Leave out exact duplicate files; they would count the same photo twice.
- After changing any `checks.headcount` setting, re-run and compare.

Current ground truth: 2 photos, both counted exactly by both detectors. That's too few to
mean much yet.

### Pilot results on real photos (12 MP)

The pilot used 21 real photos and compared them with the Excel counts. Those are a field
worker's estimates, not verified truth.

| Person-detector setting | Within ±1 of Excel | Average difference | Time per photo |
|---|---|---|---|
| full image + 2×2 tiles | 5 of 21 | 4.0 people | ~7 s |
| full image + 3×3 tiles | 6 of 21 | 4.5 people | ~10 s |
| full image + 4×4 tiles | 8 of 21 | 3.1 people | ~15 s |

Deep classrooms with many small back-row heads benefit from finer tiles, so **4×4 is the
default** (`checks.headcount.tiles: 4`). Set it to 2 for speed. One cost of 4×4: on a sample
photo it also boxed a human-anatomy poster as a person.

To compare settings on your own photos:

```powershell
python evaluate_headcount.py --ground-truth "real data\Partial Data worksheet.xlsx" ^
    --file-column "photo url" --count-column "total students" --photos-dir "real data" ^
    --tiles 4 2 3 --review-csv work\headcount_review.csv
```

This writes `work\headcount_review.csv`:
- one row per photo, with the counts at each setting;
- `NEEDS REVIEW` where the first setting differs by more than ±1;
- an empty `verified_count` column for a reviewer to fill in from the numbered boxes.

Re-running **updates only the detection columns**. Everything else, including `verified_count`,
is left exactly as it was, and a timestamped backup of the sheet is saved next to it first.

Once reviewers have filled in `verified_count` (a number, or a range such as `33-35`), compare
all three counts without re-running detection:

```powershell
python evaluate_headcount.py --compare-review work\headcount_review.csv
```

For each photo, and in total, this reports:

- **a) Model vs verified count:** how accurate the model is.
- **b) Excel (field counter) vs verified count:** how accurate the human counter is.
- **c) Model vs Excel:** what the live check would report.

A count *agrees* if it's within the tolerance of the verified range. The results are written to
`work\headcount_review_comparison.csv`.

## Reading documents (beneficiary reports)

`check_documents.py` reads a document into a schema (fields plus table columns, set in
`config.yaml` under `documents.schemas`) and checks the values.

```powershell
python check_documents.py samples\Panchayat_12_Dupatiya.pdf
python check_documents.py samples\Panchayat_12_Dupatiya.pdf --reference work\documents\reference_panchayat12.csv
```

**Engines.** `documents.engine` picks one:

- `local` (default): RapidOCR on this computer. Photographed pages are straightened
  (row slope per strip of the page, column lean). The header row gives the column positions,
  and text is grouped into rows. Scheme names wrapped over two lines are joined.
- `sarvam`: Sarvam Document Intelligence schema extraction. It **sends the document to
  Sarvam's cloud**, so it only runs when `documents.sarvam.enabled: true`. Otherwise it stops
  before any network call. The key is read from `.env` (`SARVAM_API_KEY`, gitignored).

**Checks** (panchayat report):

- rows read = stated total
- serial numbers continuous: gaps, repeats and out-of-order numbers are each reported
- reporting month is a month name
- phone is 10 digits starting 6–9; only spaces and dashes are removed first
- date is valid in one of the configured formats (day first)
- date's month = the row's reporting month
- date is inside the report period printed in the title or footer
  (`report_period.period_if_missing` when none is printed), and in the report's usual year
- phone used on more than `phone_reuse.max_uses` rows (default 3)
- empty values
- OCR confidence below `low_confidence.threshold`, even if the format is valid

Every check's status is configurable. All are FLAG while the engine is local: an OCR misread
can't be told apart from a real error until accuracy is measured.

**Nothing is auto-corrected.** Values are shown exactly as read. The normalised phone and date
sit beside them for information only.

**Outputs.** Both hold names and phone numbers, so both are gitignored. The console shows
counts only.

- `reports\documents\<name>.xlsx`, with three sheets: Summary, Rows (values, normalised
  values, lowest confidence, status, reasons) and Checks (one line per finding).
- `work\documents\<name>_rows.csv`

**Accuracy.** `--reference` compares the engine's output with a hand-checked CSV. Columns:
page, serial, month, ip_name, name, phone, scheme, date, verified, notes. It prints the share
of cells exactly right per column, and the kinds of errors. The details go to
`work\documents\<name>_accuracy_detail.csv`.

## Declaration forms (partner workbooks)

Partner workbooks (CINI, SWASTI and others) have a **Declaration** column linking each
beneficiary row to a Google Drive file: a scanned list of beneficiaries, or a letter. The
pipeline downloads every linked file once, reads it with local RapidOCR, and checks that each
Excel row's person is on the form linked to it.

```powershell
# everything in one go (known workbooks in config.yaml; public files, no login)
python tools\run_declaration_pipeline.py
python tools\run_declaration_pipeline.py --limit 5                 # first 5 forms only
python tools\run_declaration_pipeline.py --workbook "real data"    # every workbook in a folder
python tools\run_declaration_pipeline.py --clean                   # delete forms + OCR cache afterwards

# or step by step
python tools\download_declarations.py --dry-run          # count links, no network
python tools\download_declarations.py --no-login --limit 3
python check_declarations.py --limit 3
```

**Workbooks.** Put them in `real data\` (gitignored). The Declaration column is found by its
header text (`declarations.header_names`) on whichever sheet has it. If it's missing, or on more
than one sheet, the run stops and names the file. Add the workbook to `declarations.workbooks`
with its `sheet:` (CINI and SWASTI both have a `WS` copy sheet, so their sheet is set).
Expected link counts are optional: CINI 22, SWASTI 51, total 73 are kept as a self-test. A count
mismatch stops before any network request (`--yes` overrides).

**Download** (`tools\download_declarations.py`, the declaration exceptions in CLAUDE.md).

- `--no-login`: plain HTTPS, only to `declarations.allowed_hosts`. It sends no cookies or
  credentials and never reads `.env`. Redirects are checked one by one.
- The default mode signs in with your own read-only Google login. The client ID, secret and
  token live in `.env`.
- Files go to `samples\declarations\<fileID>.<ext>`. Each file is downloaded once, even if many
  rows or workbooks link to it. Re-runs skip files already on disk.

Statuses:

| Status | Meaning |
|---|---|
| downloaded | a real PDF or image (checked by its first bytes) |
| dead_link | 404 / 410 |
| no_access | sign-in page, 401/403 or "request access": not followed |
| unsupported_type | not a PDF or image |
| too_large | over `max_file_mb` |
| failed | anything unexpected (details only in `work\declaration_errors.log`) |
| blocked | Google quota or "unusual traffic" page: **the run stops**, nothing is worked around |

**Check** (`check_declarations.py`). For each form:

1. Pages are loaded, upscaled if small, and turned upright. Sideways or badly read pages are
   tried at 90/180/270°.
2. Each page is read with RapidOCR.
3. The table is rebuilt: header words give the columns (`declaration_check.form_columns`), and
   vertical position gives the rows.
4. The form is classified as a beneficiary **list** or a **letter**.

**Indian-script forms.** If the English reading looks doubtful (few letters, or low word
confidence), the first page is probed with RapidOCR's Hindi, Tamil, Telugu and Kannada models
(`declaration_check.indic`). If one of them reads clearly better than English, the whole form is
read in that script and spelled in English letters by `translit.py` (rule-based, local), so the
names can be compared with the Excel. The report shows each value both ways, e.g.
`ram kumar [राम कुमार]`. These rows are never better than FLAG (`indic.min_result`), because the
English spelling needs checking by eye. Forms that read well in no script are skipped as
probably handwritten. There is no Malayalam or Bengali model.

**Sarvam (cloud, off by default).** Forms read in an Indian script, or skipped as unreadable,
can be read by Sarvam Document AI instead (`declaration_check.sarvam`). It returns each person's
name in English letters and in its own script, plus phone, scheme and DOB. For letters it returns
the date, the declared count and whether the letter is signed. This sends the form file (under a
neutral name) to Sarvam, so it runs only when both `enabled` and `retention_confirmed` are true.
Turn on `retention_confirmed` only after checking the Sarvam workspace's data retention setting (zero, or Sarvam's default of about 45 days, as the maintainer chooses).
The key goes in `.env` as `SARVAM_API_KEY`.

```
python check_declarations.py --sarvam-dry-run      # forms, pages and cost; sends nothing
python check_declarations.py --sarvam-limit 1      # send at most 1 form this run
python check_declarations.py --sarvam-forms 1 5 --sarvam-max-pages 60   # also send these forms (even English), within 60 pages
```

- Each answer is cached as `cache\declarations\<file>.sarvam.json`, so a form is never paid for
  twice.
- Each run sends at most `max_forms_per_run` forms (default 1).
- If credit runs out (HTTP 402) or the key is refused, sending stops and the local reading is
  kept.
- Sarvam rows are never better than FLAG (`sarvam.min_result`), and the report's *Read by*
  column shows which forms Sarvam read.

OCR results are cached in `cache\declarations\`, so re-runs only redo matching.

Each Excel row linked to the form is then looked for in it:

- **Name:** tolerant comparison. Titles are dropped and Kr/Md are expanded for comparison only.
  Words glued onto the name, such as a father's name, are ignored.
- **Phone:** the 10-digit mobile number is used as a second signal.
- **Then:** scheme and DOB are compared.

| Match status | Result |
|---|---|
| Found | PASS (FLAG if phone, scheme or DOB differ) |
| Similar name | FLAG |
| Weak match (short name), when only one name word matched | FLAG |
| Found by phone only | FLAG |
| Found in text, not in a table row | FLAG |
| Found in a different file | FLAG |
| Not found / Dead link | FAIL, shown as **FLAG** until accuracy is measured (`declaration_check.measured`) |
| No access / Letter only / Skipped / Not checked | FLAG |

Letters are also checked for:

- their date
- the declared count against the number of linked Excel rows
- a signature block. OCR can't see a signature, so a missing block is a FLAG to check by eye.

Nothing is auto-corrected. Every value is shown exactly as read.

**Report** `reports\declarations\declarations_<time>.xlsx` (gitignored: names, phones and DOBs).
Sheets:

- **Summary**
- **Rows:** one per Excel row. It shows the Excel values next to the form values as read, the
  name similarity, *matched by phone* and *matched by name only*, and the reasons.
- **Needs human check**
- **Forms:** type, pages, rotation, columns found, rows read against rows linked, and letter
  fields.
- **Form rows (as read)**
- **Skipped non-English:** file names only.
- **Dead links**

The console shows counts only.

**Accuracy.** Pick 3 to 5 forms and make a blank reference sheet:
`python evaluate_declarations.py --make-template --report <report> --forms 1 3 5`. Values are
left blank on purpose, so the reviewer isn't led by the OCR. The reviewer then fills in
`work\declaration_reference.csv`:

- each value as it appears on the form
- `handwritten` yes/no
- `?` for anything illegible

Then run `python evaluate_declarations.py --report <report>`. It gives per-field accuracy for
name, scheme, DOB and phone, split by printed and handwritten. Thresholds are not tuned to the
result.

## Speed

Measured on this laptop (12 CPU threads, no GPU):

| Step | Time |
|---|---|
| Stamp OCR | ~3.8 s per photo |
| Person detector, 2×2 tiles (samples, 2 MP) | ~4.3 s per photo |
| Whole check per photo, 12 MP pilot photos | ~7 s (2×2 tiles) / ~15 s (4×4 tiles) |
| Duplicate check: fingerprint + index search | ~0.07 s per photo while building; ~0.01 s against an existing index |

**For 1,000 photos:** about **2 hours** at 2×2 tiles or **4 hours** at 4×4 tiles. The duplicate
stage adds only about **2 minutes**; the old every-pair comparison would have taken ~84
minutes.

**Benchmark** (`python tests\benchmark_duplicates.py`): 1,000 synthetic images plus the
samples are indexed in 132 s. All six test copies are still caught: exact, resized,
recompressed, cropped (665 matching points), heavily cropped (420) and edited stamp. There
were 0 false matches.

Each report's *Run Info* sheet logs the per-photo times, the total and the duplicate stage,
and the console prints them.

## Testing

```powershell
python tests\build_test_set.py
```

This builds `tests\data\` from the sample photos and runs the checker. The report goes to
`reports\photo_check_test.xlsx` and the images to `reports\annotated\photo_check_test\`.
The test set covers:

- exact, resized, recompressed and cropped copies
- a copy with an edited stamp (weekday, time and latitude changed)
- two copies with phone-style EXIF (one consistent, one with wrong time and GPS and editing
  software) and one photo cropped above the stamp ("no stamp found")
- a batch that matches a photo (to exercise PASS)
- photos with no batch, an unknown batch, and a missing file
- a **synthetic** PIN directory (`pincode_SYNTHETIC_test.csv`, made-up offices and coordinates)
  covering: within range, too far, PIN missing, no coordinates, widely spread offices, a
  swapped lat/long row and an outlier row. It is for testing only; never use it for real
  checks.

`tests\data\` holds copies of real photos, so keep it local.

## Known limits

- **PIN directory not yet tested.** The distance check has only been tested against a synthetic
  file. Once the real file is in `data\`, check a few known villages before trusting the 10 km
  limit. Rural PINs can be large, and some office coordinates in the official data are wrong.
- **Headcount accuracy is measured on only two photos** (see *Measuring headcount accuracy*).
  Both were well lit and facing the camera. Expect more disagreement (so more FLAGs) with dark
  photos, people facing away, or very large groups. On a heavily cropped copy, the combined
  count was off by 1–2.
- **Duplicate index at large scale.** The fast lookup is rebuilt when a run starts. That takes
  about 2 s per 1,000 indexed photos, so about 3–4 minutes at 100,000. Beyond that, a
  persistent nearest-neighbour index would be needed.
- **Headcount on real photos.** Against the Excel counts, the model mostly counts *fewer*
  people, especially in deep classrooms where back-row heads are small. Some people also sit
  behind the stamp, in the excluded zone. Whether the model or the Excel count is wrong in each
  case is decided only after reviewers fill in `verified_count`.
- **Cropped stamps.** When a photo is cropped so the stamp is cut off, the stamp checks are
  FLAG ("could not read"). The duplicate check still catches the crop.
- **Non-image files.** Only image files are checked. PDFs in the folder are listed as skipped.

**PaddleOCR-VL (optional second reader, local).** `vl_reader.py` reads forms with the
PaddleOCR-VL 1.6 document model (Apache-2.0) on the CPU, in its own environment because
PaddlePaddle has no Python 3.14 build:

```
py -3.14 -m venv .venv-vl
.venv-vl\Scripts\pip install torch --index-url https://download.pytorch.org/whl/cpu
.venv-vl\Scripts\pip install "transformers>=5" accelerate pillow pypdfium2 numpy pyyaml openpyxl
.venv-vl\Scripts\python vl_reader.py --forms 1 5       # caches cache\declarations\<file>.vl.json
python check_declarations.py --reader vl               # use those answers where complete
```

It runs in float32 with the generation cache on (both matter: about 5x and 50x faster), but
still takes about 2–5 minutes per page on a laptop CPU, so use it only on forms worth a second
reading. On the first forms tried it agreed with RapidOCR on 99.8% of name words.
