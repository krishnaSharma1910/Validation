# Project history and status

What has been built so far, the decisions behind it, measured results and open items.
Up to date as of 17 Nov 2026. It contains counts and results only, never personal data.

## Timeline

| Date | Commit | What |
|---|---|---|
| 3 Nov | `631e62e` | Photo checker: stamp OCR (RapidOCR), date / location / weekday / plus code / time checks, headcount (YuNet + YOLOX-L), Excel report with annotated images, accuracy harness, PIN directory loader |
| 3 Nov | `c7bf33f` | EXIF cross-check (FLAG only), persistent duplicate index, real-photo evaluation, "no stamp found" vs "stamp unreadable" |
| 3 Nov | `b4b17f8` | People partly behind the stamp now count (only detections more than 60% inside the stamp area are dropped); reviewer comparison; tolerance ±3 |
| 16 Nov | `fb0445f` | 4×4 tiles made the default; optional double-box fix (off); `--set` overrides; report link guard |
| 16 Nov | `7aa989a` | Document reader: engine adapter (local + Sarvam, disabled), panchayat report checks, accuracy against a reference |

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

### Known issues

- **Sample photo over-count:** on sample Class-7, 4×4 gives 33 against a true 31. An anatomy
  poster is boxed as a person, and there is an edge double. That is still within ±3.
- **Partly hidden people** are missed in deep classrooms.
- **PIN directory not loaded:** `data/pincode_directory.csv` must be downloaded by hand from
  data.gov.in (see the README). Until then, the distance check is FLAG.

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
