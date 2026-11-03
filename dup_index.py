"""Persistent duplicate index: find re-used photos across runs without comparing every pair.

Stored per photo (SQLite, in the gitignored index/ folder): file hash, perceptual
hash, ORB feature points and descriptors, plus file name, batch, photo date and
when it was checked. Never the photo itself. Fingerprints are still derived from
real people's photos, so the index stays local.

Checking a new photo:
  1. exact file hash lookup                       -> exact copy
  2. perceptual-hash Hamming search over all      -> resized / recompressed copy
  3. ORB "voting": the photo's strongest features are looked up in a FLANN-LSH
     index of every stored photo's strongest features; the few photos with the
     most votes are candidates                    -> possibly cropped / edited
  4. detailed matcher (RANSAC) on those candidates only.
So the cost per photo grows slowly with the index size instead of linearly with
every other photo, and the all-pairs comparison is gone.
"""

import hashlib
import sqlite3
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import cv2
import imagehash
import numpy as np
from PIL import Image

SCHEMA = """
CREATE TABLE IF NOT EXISTS photos (
    id          INTEGER PRIMARY KEY,
    sha256      TEXT NOT NULL,
    phash       INTEGER NOT NULL,
    file_name   TEXT NOT NULL,
    batch       TEXT,
    photo_date  TEXT,
    checked_on  TEXT NOT NULL,
    run_id      TEXT NOT NULL,
    points      BLOB NOT NULL,   -- float32 N x 2 keypoint positions (on the resized grey image)
    descriptors BLOB NOT NULL    -- uint8 N x 32 ORB descriptors, strongest first
);
CREATE INDEX IF NOT EXISTS idx_sha ON photos(sha256);
"""


@dataclass
class Fingerprint:
    sha256: str
    phash: int                 # unsigned 64-bit
    points: np.ndarray         # float32 N x 2
    descriptors: np.ndarray    # uint8 N x 32


@dataclass
class Record:
    id: int
    sha256: str
    phash: int
    file_name: str
    batch: str | None
    photo_date: str | None
    checked_on: str
    run_id: str
    points: np.ndarray
    descriptors: np.ndarray


@dataclass
class Match:
    pos: int           # position of the matched record in DuplicateIndex.records
    record: Record
    kind: str          # "exact", "near", "crop"
    detail: str        # e.g. "perceptual distance 2", "640 matching points"


def fingerprint(raw: bytes, img: Image.Image, n_features: int, mask_bottom: float) -> Fingerprint:
    gray = np.array(img.convert("L"))
    scale = 1000 / max(gray.shape)
    gray = cv2.resize(gray, None, fx=scale, fy=scale)
    mask = np.full(gray.shape, 255, np.uint8)
    mask[int(gray.shape[0] * (1 - mask_bottom)):, :] = 0  # every GPS Map Camera photo shares the stamp band
    kps, desc = cv2.ORB_create(n_features).detectAndCompute(gray, mask)
    if desc is None:
        pts, desc = np.zeros((0, 2), np.float32), np.zeros((0, 32), np.uint8)
    else:
        order = np.argsort([-k.response for k in kps])  # strongest first, so retrieval can use a prefix
        pts = np.float32([kps[i].pt for i in order])
        desc = desc[order]
    return Fingerprint(hashlib.sha256(raw).hexdigest(), int(str(imagehash.phash(img)), 16), pts, desc)


def ransac_inliers(a_pts, a_desc, b_pts, b_desc) -> int:
    """Matched points consistent with one geometric transform (crop / resize / slight rotation)."""
    if len(a_desc) < 8 or len(b_desc) < 8:
        return 0
    pairs = cv2.BFMatcher(cv2.NORM_HAMMING).knnMatch(a_desc, b_desc, k=2)
    good = [m for m, n in (p for p in pairs if len(p) == 2) if m.distance < 0.75 * n.distance]
    if len(good) < 8:
        return 0
    src = a_pts[[m.queryIdx for m in good]]
    dst = b_pts[[m.trainIdx for m in good]]
    _, mask = cv2.findHomography(src, dst, cv2.RANSAC, 5.0)
    return int(mask.sum()) if mask is not None else 0


def _to_signed(u: int) -> int:
    return u - (1 << 64) if u >= (1 << 63) else u


def _to_unsigned(s: int) -> int:
    return s + (1 << 64) if s < 0 else s


class DuplicateIndex:
    def __init__(self, path: Path, dc: dict, run_id: str | None = None):
        self.dc = dc
        self.run_id = run_id or datetime.now().strftime("%Y%m%d_%H%M%S")
        self.today = datetime.now().strftime("%d/%m/%Y")
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(path)
        self.db.executescript(SCHEMA)
        self.records: list[Record] = [self._row(r) for r in self.db.execute(
            "SELECT id, sha256, phash, file_name, batch, photo_date, checked_on, run_id, points, descriptors FROM photos")]
        self.loaded = len(self.records)
        self._phashes = np.array([r.phash for r in self.records], dtype=np.uint64)
        self._by_sha: dict[str, list[int]] = {}
        for pos, r in enumerate(self.records):
            self._by_sha.setdefault(r.sha256, []).append(pos)
        self._build_retrieval()

    @staticmethod
    def _row(r) -> Record:
        pts = np.frombuffer(r[8], np.float32).reshape(-1, 2)
        desc = np.frombuffer(r[9], np.uint8).reshape(-1, 32)
        return Record(r[0], r[1], _to_unsigned(r[2]), r[3], r[4], r[5], r[6], r[7], pts, desc)

    def _build_retrieval(self) -> None:
        """FLANN-LSH over the strongest features of every photo indexed so far.

        key_size 20 without multi-probe was ~50x faster than the usual 12/1 on the
        1,000-image benchmark (11 ms vs 577 ms per lookup) while true crops still
        got 66-100 votes against at most 3 for unrelated images.
        """
        k = self.dc["retrieval_features"]
        self.flann = None
        self.flann_size = len(self.records)
        # Photos added after this build are searched by one brute-force matcher (few photos).
        self.pending = cv2.BFMatcher(cv2.NORM_HAMMING)
        self.pending_pos: list[int] = []
        descs = [r.descriptors[:k] for r in self.records]
        if any(len(d) for d in descs):
            self.flann = cv2.FlannBasedMatcher(dict(algorithm=6, table_number=6, key_size=20, multi_probe_level=0),
                                               dict(checks=32))
            # Empty descriptor sets would shift image indices, so give them one dummy row.
            self.flann.add([d if len(d) else np.zeros((1, 32), np.uint8) for d in descs])
            self.flann.train()

    def __len__(self) -> int:
        return len(self.records)

    # ------------------------------------------------------------ search

    def _vote(self, fp: Fingerprint) -> dict[int, int]:
        """Record position -> number of the photo's strongest features that point to it."""
        k = self.dc["retrieval_features"]
        query = fp.descriptors[:k]
        votes: dict[int, int] = {}
        if len(query) == 0:
            return votes
        if self.flann is not None:
            for pair in self.flann.knnMatch(query, k=2):
                if len(pair) == 2 and pair[0].distance < 0.8 * pair[1].distance and pair[0].distance < 64:
                    votes[pair[0].imgIdx] = votes.get(pair[0].imgIdx, 0) + 1
        if self.pending_pos:
            for pair in self.pending.knnMatch(query, k=2):
                if len(pair) == 2 and pair[0].distance < 0.8 * pair[1].distance and pair[0].distance < 64:
                    pos = self.pending_pos[pair[0].imgIdx]
                    votes[pos] = votes.get(pos, 0) + 1
        return votes

    def find(self, fp: Fingerprint, skip: set[int] = frozenset()) -> list[Match]:
        dc = self.dc
        matches: dict[int, Match] = {}
        for pos in self._by_sha.get(fp.sha256, []):
            if pos not in skip:
                matches[pos] = Match(pos, self.records[pos], "exact", "identical file")
        if len(self._phashes):
            x = self._phashes ^ np.uint64(fp.phash)
            dist = np.unpackbits(x.view(np.uint8).reshape(-1, 8), axis=1).sum(axis=1)
            for pos in np.nonzero(dist <= dc["phash_max_distance"])[0]:
                pos = int(pos)
                if pos not in skip and pos not in matches:
                    matches[pos] = Match(pos, self.records[pos], "near", f"perceptual distance {int(dist[pos])}")
        votes = self._vote(fp)
        candidates = sorted((p for p, v in votes.items() if v >= dc["min_votes"] and p not in matches and p not in skip),
                            key=lambda p: -votes[p])[:dc["candidates"]]
        for pos in candidates:
            r = self.records[pos]
            inl = ransac_inliers(fp.points, fp.descriptors, r.points, r.descriptors)
            if inl >= dc["feature_min_inliers"]:
                matches[pos] = Match(pos, r, "crop", f"{inl} matching points")
        return list(matches.values())

    # ------------------------------------------------------------ update

    def same_submission(self, fp: Fingerprint, file_name: str, batch: str | None) -> int | None:
        """Position of an earlier record of this exact file for the same photo name and batch (a re-check)."""
        for pos in self._by_sha.get(fp.sha256, []):
            r = self.records[pos]
            if r.file_name == file_name and (r.batch or "") == (batch or ""):
                return pos
        return None

    def add(self, fp: Fingerprint, file_name: str, batch: str | None, photo_date: str | None) -> int:
        cur = self.db.execute(
            "INSERT INTO photos (sha256, phash, file_name, batch, photo_date, checked_on, run_id, points, descriptors)"
            " VALUES (?,?,?,?,?,?,?,?,?)",
            (fp.sha256, _to_signed(fp.phash), file_name, batch, photo_date, self.today, self.run_id,
             fp.points.astype(np.float32).tobytes(), fp.descriptors.astype(np.uint8).tobytes()))
        self.records.append(Record(cur.lastrowid, fp.sha256, fp.phash, file_name, batch, photo_date, self.today,
                                   self.run_id, fp.points, fp.descriptors))
        self._phashes = np.append(self._phashes, np.uint64(fp.phash))
        self._by_sha.setdefault(fp.sha256, []).append(len(self.records) - 1)
        if len(self.records) - self.flann_size >= self.dc["rebuild_every"]:
            self._build_retrieval()  # keep the brute-force tail short during long runs
        elif len(fp.descriptors):
            self.pending.add([fp.descriptors[:self.dc["retrieval_features"]]])
            self.pending_pos.append(len(self.records) - 1)
        return len(self.records) - 1

    def check_and_add(self, fp: Fingerprint, file_name: str, batch: str | None,
                      photo_date: str | None) -> tuple[list[Match], int]:
        """Find duplicates of a photo, then remember it. Returns (matches, its position in the index)."""
        own = self.same_submission(fp, file_name, batch)
        matches = self.find(fp, skip={own} if own is not None else set())
        if own is None:
            own = self.add(fp, file_name, batch, photo_date)
        return matches, own

    def save(self) -> None:
        self.db.commit()

    def close(self) -> None:
        self.db.close()
