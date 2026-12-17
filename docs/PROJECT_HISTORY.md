# Project history and status

What has been built so far, the decisions behind it, measured results and open items.
Up to date as of 20 Nov 2026. It contains counts and results only, never personal data.

## Timeline

| Date | Commit | What |
|---|---|---|
| 3 Nov | `631e62e` | Photo checker: stamp OCR (RapidOCR), date / location / weekday / plus code / time checks, headcount (YuNet + YOLOX-L), Excel report with annotated images, accuracy harness, PIN directory loader |
| 3 Nov | `c7bf33f` | EXIF cross-check (FLAG only), persistent duplicate index, real-photo evaluation, "no stamp found" vs "stamp unreadable" |
| 3 Nov | `b4b17f8` | People partly behind the stamp now count (only detections more than 60% inside the stamp area are dropped); reviewer comparison; tolerance ±3 |
| 16 Nov | `fb0445f` | 4×4 tiles made the default; optional double-box fix (off); `--set` overrides; report link guard |
| 20 Nov | (this branch) | Male/female split of the headcount, tested on the 21 real photos |
| 20 Nov | `0aa4466` | Akshit: rule exception for a one-off Google Drive download helper for declaration forms (read-only, tokens in `.env`) |
| 20 Nov | `1df0093` | CLAUDE.md: Krishna and Akshit can each commit, push, merge and change rules, keeping the other informed |
| 16 Nov | `7aa989a` | Document reader: engine adapter (local + Sarvam, disabled), panchayat report checks, accuracy against a reference |
| 24 Nov | (krishna/swasti-geotag-review) | SharePoint photo-link helper `tools/fetch_from_links.py` (own Microsoft login, read-only); rule exception in CLAUDE.md |
| 15 Dec | (krishna/swasti-geotag-review) | `swasti_review.py`: geotag review of a programme workbook; headcount fixes for photos with no stamp and sideways photos |

## Photo checker

### Pilot data

- **21 real classroom photos**, in the local `real data/` folder. They were never committed or
  sent anywhere.
- **Records:** `DA_Format_FY26-27.xlsx`, with photos mapped to records by file name.
- **Excel headcounts:** the field worker's estimates. The owner then filled in a
  **verified count** for every photo, as ranges (min/max) for 5 of them.

### Headcount method

- **Detection:** YOLOX-L persons run on the full image plus 4×4 overlapping tiles. Detections
  cut by an inner tile edge are dropped.
- **Faces:** YuNet faces; faces smaller than 1.0% of the long side are ignored, which removes
  faces on posters.
- **Combined count:** person boxes plus faces that match no person box (global matching).
- **Stamp area:** detections more than 60% inside the stamp or map thumbnail are ignored.
- **Statuses:** headcount gives PASS or FLAG only, never FAIL. It is FLAG when there is no
  expected count, when the count is off by more than the tolerance, or when the face and
  person counts disagree.

### Measured on the 21 real photos (4×4 tiles, tolerance ±3)

| Comparison | Agree | Average gap | Bias |
|---|---|---|---|
| a) Model vs verified count | 16 / 21 | 1.9 | −0.1 |
| b) Excel vs verified count | 18 / 21 | 2.2 | +1.9 |
| c) Model vs Excel (the live check) | 14 / 21 | 3.6 | −2.1 |

### Double-box fix

The fix (`drop_nested_boxes`) drops a person-only box that lies more than 70% inside another
person's box. It was tested ON against OFF on all 21 photos:

- **ON:** 8 / 21 agree. It removes 75 boxes in total.
- **What ON gets right:** it fixes the 3 over-counted photos.
- **What ON gets wrong:** it also drops real, partly hidden people.
- **Why OFF scores better:** with the fix OFF, some double boxes happen to cancel out missed
  people.
- **Decision: keep it OFF.**

The model's real weakness is people partly hidden behind others. A stricter duplicate rule
(e.g. requiring a shared face) or better detection of partly hidden people should be measured
the same way before switching anything on.

### Other results

- **EXIF:** 21 / 21 PASS on the real photos. One FLAG was caused by a parser bug ("Lat12.34"),
  which is fixed.
- **Duplicates:** a 1,000-image synthetic benchmark caught all 6 test copies (exact,
  resized, recompressed, cropped, heavily cropped, edited stamp), with 0 false matches.
- **Speed:** about 15 s per 12 MP photo at 4×4 tiles, so about 4 hours per 1,000 photos.
- **Report:** every FLAG row links to its annotated image. A missing image shows
  "ANNOTATED IMAGE MISSING".
- **Viewer:** a local viewer page, `reports/gallery/index.html` (gitignored), shows fix OFF and
  fix ON side by side, with the box legend and a tile-grid picture. It is built from
  `reports/annotated/`.

### Leg-only boxes (24 Nov)

- **Problem:** with 4×4 tiles, a tile that starts at a standing person's waist sees only their
  legs and boxes them as a person. That adds a person, and the male/female step then reads the
  waist as a "head" and guesses (seen as three "M" boxes on girls' legs in an August photo).
- **Why it got through:** boxes touching an inner tile edge are dropped as cut, but only within
  a fixed 4 px, and the leg boxes started 1–5 px past it.
- **Tried, rejected:** a wider edge margin (2% / 4% of the tile) dropped real people: model
  within ±3 of verified fell from 16/21 to 11/21 and 9/21. `tile_edge_margin` stays 0.
- **Tried, rejected:** dropping any face-less box starting at a tile edge under someone already
  counted removed 8 boxes on the 21 photos, 6 of them real seated students (checked by eye).
- **Adopted (`drop_lower_body_fragments`):** as above, but only tall, narrow boxes (height ≥ 1.5 ×
  width). On the 21 photos it removes 2 boxes, both body fragments; agreement with the verified
  counts stays 16/21. On the August photo it removes the three leg boxes (25 → 22). Dropped boxes
  are drawn as thin orange "dup".

### Folder counts and re-run cache (24 Nov)

- `count_folder.py` remembers each counted photo (content fingerprint + settings fingerprint) in
  `work/folder_count_cache.jsonl`. Tested on the 4 August photos: a second run took 1 s instead of
  55 s with identical counts and pixel-identical boxed images; an interrupted run (cache cut
  mid-line) reused 2 and counted 2; a renamed copy was recognised; changing tiles, the leg-box rule
  or the gender cut-off changes the settings fingerprint, so everything is counted again.
- Speed in performance mode: about 12–14 s per photo (stamp 2 s, people 6.5 s, male/female 3 s).
  A 2 min/photo run on 24 Nov was the machine, not the code.

### Workbook geotag review: Swasti / ICICI (14–15 Dec)

- **Data:** 112 batches, 3,194 learners, 444 photo links (448 sides), 483 photos from 4 ZIPs.
  439 links matched a file exactly; 4 links point at files that don't exist; 1 batch has no links;
  1 link is a folder of 2 photos.
- **Two headcount fixes (shared code, `headcount.py` / `count_folder.py`):**
  - Photos with **no stamp** no longer lose the default stamp regions (about 22% of the photo) to
    the stamp filter. One photo went from 9 to 24 people (reviewer ~23).
  - **Sideways content** (camera turned, file not rotated): if a 90° turn finds at least 3 faces
    and twice as many as upright, the photo is counted turned. One photo went from 5 to 27
    (reviewer ~25). 2 of 427 photos were turned. Cache entries record both checks, so only
    affected photos are counted again.
- **Cross-batch duplicates:** a photo already in the saved index took nearly all lookup votes for
  itself, hiding matches in other batches on re-runs. This run's photos are now compared in a
  fresh in-memory index first; two runs gave identical results.
- **Rules set by Krishna on 15 Dec** after comparing with the reviewer (56 batches, 224 photos):

  | Rule | Agreement with reviewer | Reviewer Match failed on headcount |
  |---|---|---|
  | headcount ±1, same position 60, cross-batch copies = Mismatch | 50% | 91 of 115 |
  | headcount max(3, 10%) either way, same position 150, cross-batch = note | 62% | 57 of 115 |
  | headcount flat ±2 (17 Dec), rest as above | 53% | 80 of 115 |

  The tool is within ±3 of the reviewer's "~N visible" on 36 of 65 photos (±5: 53); mean
  difference −2.2. The reviewer accepts photos showing from about 81% of the learners up to +10,
  and their "~N" is rounded to 5, so it can't settle the last few percent: a hand count of about
  10 photos would.
- **17 Dec: flat ±2** (programme team's rule; Krishna). Agreement with the reviewer 53%; reviewer
  Match failed on headcount 80 of 115. New `report` command: workbook copy with a tool copy of the
  Working Sheet and a Tool vs Reviewer sheet, verified in Excel. In the tool copy, Final Status (a
  formula over all checks) moves from Clean to Clarification on 421 learner rows in 15 batches.
- **17 Dec: location by state only** (Krishna: PINs can differ a little and are not the source of
  truth). The state is read from the stamp address (405 of 421 readable stamps name it), else from
  the PIN's first two digits; a differing PIN is a "check:" note. Location problems went from 122
  sides to 4 (one batch whose sheet says Tamil Nadu with an Idukki district; its stamps say Kerala),
  plus 6 sides more than 200 m from the others. Agreement with the reviewer 49%: the reviewer also
  flagged PIN / place-name differences inside the same state (14 photos).
- **All 112 batches, ±2 and state only:** Match 119, Mismatch 321, Missing 8 sides; 1 batch has all
  4 sides Match. Before the state change: Match 82, Mismatch 358. Under the 15 Dec rule: Match
  122, Mismatch 318, with 7 batches all Match.
- 28 sides in 12 batches are byte-identical to another side of the same batch (5 of them passed
  by the reviewer, listed for a check by eye).

### Known issues

- **Sample photo over-count:** on sample Class-7, 4×4 gives 33 against a true 31. An anatomy
  poster is boxed as a person, and there is an edge double. That is still within ±3.
- **Partly hidden people** are missed in deep classrooms.
- **PIN directory not loaded:** `data/pincode_directory.csv` must be downloaded by hand from
  data.gov.in (see the README). Until then, the distance check is FLAG.

### Male / female split (20 Nov)

- **Model:** ViT trained on FairFace ([dima806/fairface_gender_image_detection](https://huggingface.co/dima806/fairface_gender_image_detection),
  Apache-2.0; base model Apache-2.0). It is converted once to ONNX and runs locally.
  Rejected: InsightFace (non-commercial) and models with no stated licence.
- **What gets classified:** each counted person's face, or, with no face found, the head area at
  the top of their body box (`head_from_body`).
- **Unknown:** below `min_confidence`, the person is unknown, never guessed. The cut-off was 0.70 and
  is now 0.55: the model scores teenagers lower than adults, so at 0.70 clear faces were left
  unknown (see the table).
- **Status:** information only, so no PASS/FLAG/FAIL of its own.
- **Reference:** the Excel's male/female columns were counted from the photos themselves
  (owner confirmed).

| Against the Excel counts (±3), 21 photos | Faces only, cut-off 0.70 | + head area, 0.70 | + head area, 0.55 (default) |
|---|---|---|---|
| Male and female both within | 3/21 | 10/21 | 12/21 |
| Male within | 5/21 | 11/21 | 13/21 |
| Female within | 13/21 | 18/21 | 18/21 |
| Unknown | 25% | 9% | 1% |

Tighter face crops and a mirrored second look were also tried; neither helped.

- **Remaining male shortfall:**
  - The total count is 45 people short (759 vs 804), mostly back-row boys.
  - Of the people it labels, 52% are male against the Excel's 56%.
- **Sample photos:** 10 M / 13 F against a hand count of 9 boys / 14 girls, and 17 M / 13 F / 3
  unknown against 17 boys / 14 women and girls.
- **Speed:** about 26 s per photo including the split.

## Document reader

### Design

- **Interface:** one call, `extract(document, schema)`. The schema lives in `config.yaml`
  (`documents.schemas`).
- **Engines:** `documents.engine: local | sarvam`.
- **`local` engine:**
  - It takes the page photo out of the PDF at full resolution with pypdfium2.
  - RapidOCR reads the text.
  - It straightens the page: the row slope is measured in strips, because perspective changes
    it down the page, and the column lean is measured separately.
  - Column positions come from the header row, matched loosely (OCR misspells headers).
  - Text is grouped into rows, and wrapped cells (two-line scheme names) are joined in order.
- **`sarvam` engine:**
  - It uses Sarvam Document Intelligence schema extraction (`client.doc_ai.extract`, an async
    job).
  - It is written but **never run**. It stops before any network call while
    `documents.sarvam.enabled` is false.
  - The account currently has no credits. A test call on 16 Nov got a 402 "No credits
    available".
  - The owner must approve before any Sarvam call is made.
- **Checks:**
  - rows read = stated total
  - serial numbers continuous
  - reporting month is a month name
  - phone is 10 digits starting 6–9
  - date is valid in one of the formats (day first)
  - date's month = the row's reporting month
  - date is inside the report period (from the title or footer; config fallback) and in the
    report's usual year
  - phone used on more than 3 rows
  - empty values
  - OCR confidence below 0.90 (the threshold stays at 0.90, by the owner's decision)
- **Statuses:** all FLAG while the engine is local.
- **No auto-correction:** values are never corrected. The normalised phone and date are shown
  beside them for information only.

### Measured on `Panchayat_12_Dupatiya.pdf` (2 photographed pages, 49 rows)

- **Rows:** 49 read against a stated total of 49.
- **Reference:** a hand-read CSV, `work/documents/reference_panchayat12.csv` (gitignored). The
  owner verified 13 rows, including every row where the OCR and the reference disagreed.

| Column | Exactly right |
|---|---|
| serial | 98.0% |
| month | 98.0% |
| IP name | 100% |
| name | 91.8% |
| phone | 100% |
| scheme | 100% |
| date | 98.0% |

- **Errors:** 7 wrong cells out of 343.
  - 4 letter misreads in names
  - 1 digit misread (serial 9 read as 6)
  - 1 month misread on the same row
  - 1 date that lost a hyphen
  - no merged or missed rows
- **Caught by the checks:** 6 of the 7. The missed one is a name read at 0.94 confidence, above
  the 0.90 threshold.
- **Real finding in the document:** 6 phone numbers are each used on 5–12 rows, 43 rows in all.
  No format errors.
- **Speed:** about 20 s for 2 pages.
- **Gotcha:** saving the reference CSV in Excel reformats the dates. Edit it as text, or import
  it with the date column set to Text.

## Open items / next steps

- **Handwritten declaration form:** waits for the Sarvam engine (credits plus approval).
- **Sarvam engine:** once approved, run it on the panchayat sample and compare per-column
  accuracy against the local engine using the same reference.
- **Headcount recall** on partly hidden people, measured with `evaluate_headcount.py
  --compare-review` before any default changes.
- **Poster false positive** on sample Class-7 at 4×4.
- **PIN directory:** download it, then check a few known villages before trusting the 10 km
  limit.
- **More reports and photos:** measure accuracy on more of them before letting any check FAIL.
