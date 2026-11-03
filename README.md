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
| Duplicate | Every photo vs every other photo: identical files, resized/recompressed copies, cropped copies |
| Headcount | People counted in the photo vs learners + trainers in the records             |

Weekday, plus code and time are **tamper checks**. Someone who edits the date or
location text on a stamp rarely keeps all of these consistent.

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
  step here runs on this computer.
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
python download_models.py      # ~220 MB into models\, checksums verified
```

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

1. Put the photos in `samples\` (or change `paths.photos_dir` in `config.yaml`).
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

Other options: `--photos-dir`, `--records`, `--pin-directory` and `--config` override the
paths in `config.yaml`.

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

1. The stamp and map thumbnail are greyed out, so they're never counted. The grey area is
   placed around the stamp text OCR finds, so it follows the stamp in cropped photos.
2. **Face detector** counts faces (best for seated groups facing the camera).
3. **Person detector** counts bodies (catches people turned away or partly hidden). It runs on
   the whole photo and on four overlapping tiles, so small back-row people are found.
4. Faces and bodies are paired up. The **combined** count is all bodies, plus faces with no
   body. This is the number that gets compared.
5. Result:
   - **FLAG:** the two detectors disagree by more than the tolerance. The tool doesn't pick
     one; it asks for a human count.
   - **PASS:** combined is within ±tolerance of expected.
   - **FLAG:** combined is outside ±tolerance of expected.
6. **Confidence:**
   - **High:** the detectors agree within tolerance.
   - **Medium:** they differ by up to 15%.
   - **Low:** they differ by more than that.

**Annotated image:** each counted person has a numbered box, so a reviewer can check the count
at a glance.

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
| `checks.headcount.tolerance` | ±people allowed, both vs expected and between the two methods |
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

## Speed

Measured on this laptop (12 CPU threads, no GPU):

| Step | Time |
|---|---|
| Stamp OCR | ~3.8 s per photo |
| Person detector (full photo + 4 tiles) | ~4.3 s per photo |
| Face detector, hashes, feature extraction | ~0.5 s per photo |
| **Total per photo** | **~6–9 s** |
| Duplicate comparison | ~0.01 s per *pair* of photos |

For 1,000 photos, that's about **2 hours** of per-photo work, plus about **1.4 hours** of
duplicate comparison. The duplicate stage compares every pair (~500,000 pairs), so it grows
with the square of the photo count. Each report's *Run Info* sheet logs the per-photo times,
the total and the duplicate stage, and the console prints them.

## Testing

```powershell
python tests\build_test_set.py
```

This builds `tests\data\` from the sample photos and runs the checker. The report goes to
`reports\photo_check_test.xlsx` and the images to `reports\annotated\photo_check_test\`.
The test set covers:

- exact, resized, recompressed and cropped copies
- a copy with an edited stamp (weekday, time and latitude changed)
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
- **Duplicate stage at scale.** At several thousand photos, the every-pair duplicate comparison
  becomes the slowest step (see *Speed*).
- **Cropped stamps.** When a photo is cropped so the stamp is cut off, the stamp checks are
  FLAG ("could not read"). The duplicate check still catches the crop.
- **Duplicates across runs.** Duplicates are only found among the photos in one run. Include
  earlier photos in the manifest to catch reuse across months.
- **Non-image files.** Only image files are checked. PDFs in the folder are listed as skipped.
