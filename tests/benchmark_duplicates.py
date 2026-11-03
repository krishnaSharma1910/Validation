"""Benchmark the persistent duplicate index on 1,000 synthetic images.

1. Generates N synthetic images (random shapes, gradients, noise and text; no
   people) in tests/data/synthetic/ (gitignored), once.
2. Run 1: indexes the two sample originals + the N synthetic images into a fresh
   index (tests/data/bench_index.sqlite). Any match between them is a false
   positive.
3. Run 2: re-opens the index from disk (like a later run) and checks the test
   copies from tests/build_test_set.py (exact, resized, recompressed, cropped,
   heavily cropped, edited stamp) plus 20 unseen synthetic images. Each copy must
   be found as "same as <original>"; the unseen images must match nothing.

    python tests/build_test_set.py        # once, makes the test copies
    python tests/benchmark_duplicates.py [--n 1000]
"""

import argparse
import statistics
import sys
import time
from pathlib import Path

import cv2
import numpy as np
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from check_photos import load_config, open_photo  # noqa: E402
from dup_index import DuplicateIndex, fingerprint  # noqa: E402

DATA = Path(__file__).resolve().parent / "data"
SYNTH = DATA / "synthetic"
COPIES = DATA / "photos"
ORIGINALS = [ROOT / "samples" / "Class-6-A-B_August-25-2026.jpeg", ROOT / "samples" / "Class-7-A-B_August-19-2026.jpeg"]
EXPECTED = {  # test copy -> original it must be matched to
    "copy_exact_class6.jpeg": "Class-6-A-B_August-25-2026.jpeg",
    "copy_resized_class6.jpg": "Class-6-A-B_August-25-2026.jpeg",
    "copy_recompressed_class6.jpg": "Class-6-A-B_August-25-2026.jpeg",
    "copy_cropped_class6.jpg": "Class-6-A-B_August-25-2026.jpeg",
    "tampered_stamp_class6.jpg": "Class-6-A-B_August-25-2026.jpeg",
    "copy_cropped_heavy_class7.jpg": "Class-7-A-B_August-19-2026.jpeg",
}


def synthetic_image(seed: int, w: int = 1600, h: int = 1200) -> np.ndarray:
    rng = np.random.default_rng(seed)
    c1, c2 = rng.integers(0, 256, 3), rng.integers(0, 256, 3)
    t = np.linspace(0, 1, w)[None, :, None] if rng.random() < 0.5 else np.linspace(0, 1, h)[:, None, None]
    img = (c1 * (1 - t) + c2 * t) * np.ones((h, w, 1))
    noise = cv2.resize(rng.normal(0, 25, (h // 40, w // 40, 3)), (w, h), interpolation=cv2.INTER_CUBIC)
    img = np.clip(img + noise, 0, 255).astype(np.uint8)
    for _ in range(int(rng.integers(40, 90))):
        colour = tuple(int(v) for v in rng.integers(0, 256, 3))
        thick = -1 if rng.random() < 0.6 else int(rng.integers(1, 8))
        x, y = int(rng.integers(0, w)), int(rng.integers(0, h))
        kind = rng.integers(0, 5)
        if kind == 0:
            cv2.rectangle(img, (x, y), (x + int(rng.integers(10, 300)), y + int(rng.integers(10, 300))), colour, thick)
        elif kind == 1:
            cv2.circle(img, (x, y), int(rng.integers(5, 150)), colour, thick)
        elif kind == 2:
            pts = rng.integers(0, [w, h], (int(rng.integers(3, 7)), 2)).astype(np.int32)
            cv2.fillPoly(img, [pts], colour) if thick < 0 else cv2.polylines(img, [pts], True, colour, thick)
        elif kind == 3:
            cv2.line(img, (x, y), (int(rng.integers(0, w)), int(rng.integers(0, h))), colour, int(rng.integers(1, 10)))
        else:
            text = "".join(chr(int(c)) for c in rng.integers(65, 91, int(rng.integers(3, 10))))
            cv2.putText(img, text, (x, y), int(rng.integers(0, 8)), float(rng.uniform(0.8, 4)), colour,
                        int(rng.integers(1, 6)))
    return cv2.GaussianBlur(img, (3, 3), 0)


def ensure_synthetic(n: int) -> list[Path]:
    SYNTH.mkdir(parents=True, exist_ok=True)
    paths = [SYNTH / f"synthetic_{i:04d}.jpg" for i in range(n + 20)]  # +20 never indexed
    missing = [p for p in paths if not p.exists()]
    if missing:
        print(f"Generating {len(missing)} synthetic images ...")
        for p in missing:
            cv2.imwrite(str(p), synthetic_image(int(p.stem.split("_")[1])), [cv2.IMWRITE_JPEG_QUALITY, 85])
    return paths


def fp_of(path: Path, dc: dict):
    return fingerprint(path.read_bytes(), open_photo(path), dc["features_per_photo"], dc["feature_mask_bottom"])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--n", type=int, default=1000)
    args = ap.parse_args()
    cfg = load_config(ROOT / "config.yaml")
    dc = cfg["checks"]["duplicates"]
    if not COPIES.exists():
        sys.exit("Run tests/build_test_set.py first (it makes the test copies).")
    synth = ensure_synthetic(args.n)
    indexed, unseen = synth[:args.n], synth[args.n:]

    db = DATA / "bench_index.sqlite"
    db.unlink(missing_ok=True)

    # ---------------------------------------------------------------- run 1: build
    index = DuplicateIndex(db, dc, run_id="bench_run1")
    fp_times, search_times, false_pos = [], [], []
    started = time.perf_counter()
    for i, p in enumerate(ORIGINALS + indexed, start=1):
        t0 = time.perf_counter()
        fp = fp_of(p, dc)
        t1 = time.perf_counter()
        matches, _ = index.check_and_add(fp, p.name, "BENCH", None)
        t2 = time.perf_counter()
        fp_times.append(t1 - t0)
        search_times.append(t2 - t1)
        false_pos += [(p.name, m.record.file_name, m.kind, m.detail) for m in matches]
        if i % 250 == 0:
            print(f"  indexed {i} photos; last search {1000 * (t2 - t1):.0f} ms")
    index.save()
    build_total = time.perf_counter() - started
    index.close()

    # ---------------------------------------------------------------- run 2: reopen and query
    t0 = time.perf_counter()
    index = DuplicateIndex(db, dc, run_id="bench_run2")
    load_seconds = time.perf_counter() - t0
    print(f"\nRe-opened index with {len(index)} photos in {load_seconds:.1f}s")

    ok = True
    query_times = []
    print("\nTest copies (must be found):")
    for name, original in EXPECTED.items():
        fp = fp_of(COPIES / name, dc)
        t1 = time.perf_counter()
        matches = index.find(fp)
        query_times.append(time.perf_counter() - t1)
        hit = [m for m in matches if m.record.file_name == original]
        others = [m for m in matches if m.record.file_name != original]
        status = "CAUGHT" if hit else "MISSED"
        ok &= bool(hit) and not others
        print(f"  {status:<7} {name:<32} -> " + (f"same as {original} ({hit[0].kind}, {hit[0].detail})" if hit else "-")
              + (f"  + {len(others)} unexpected match(es)" if others else ""))

    unseen_fp = 0
    for p in unseen:
        fp = fp_of(p, dc)
        t1 = time.perf_counter()
        unseen_fp += len(index.find(fp))
        query_times.append(time.perf_counter() - t1)
    print(f"\nUnseen synthetic images: {len(unseen)} checked, {unseen_fp} false match(es)")
    print(f"False matches while building ({len(indexed)} synthetic + 2 originals): {len(false_pos)}")
    for fpm in false_pos[:10]:
        print("   ", fpm)

    n = len(ORIGINALS) + len(indexed)
    pairs = n * (n - 1) // 2
    print("\nTiming (duplicate stage only; OCR and headcount not included):")
    print(f"  fingerprint per photo: {1000 * statistics.mean(fp_times):.0f} ms (median {1000 * statistics.median(fp_times):.0f})")
    print(f"  index search per photo while building: mean {1000 * statistics.mean(search_times):.0f} ms, "
          f"last 100 {1000 * statistics.mean(search_times[-100:]):.0f} ms")
    print(f"  search per photo against the full re-opened index: {1000 * statistics.mean(query_times):.0f} ms")
    print(f"  total to index {n} photos: {build_total:.0f}s")
    print(f"  old all-pairs method for {n} photos: {pairs:,} pairs x ~10 ms = ~{pairs * 0.01 / 60:.0f} min")
    index.close()
    sys.exit(0 if ok and not false_pos and not unseen_fp else 1)


if __name__ == "__main__":
    main()
