"""Headcount for training photos: two independent detectors, combined.

- Faces:   YuNet (MIT licence), via OpenCV's built-in FaceDetectorYN.
- Persons: YOLOX-L (Apache-2.0), COCO "person" class, via ONNX Runtime.
           Run on the full image plus overlapping tiles so small, seated people
           in back rows are found.

Detection runs on the whole photo; boxes lying mostly inside the stamp or map
thumbnail are then ignored, so people partly behind the stamp still count.

Optional male/female split: each counted person whose face was found gets the
face crop classified (ViT trained on FairFace, Apache-2.0). People without a
usable face are "unknown", never guessed. Appearance-based estimate only.
Model files live in models/ (see download_models.py).
"""

import math
from dataclasses import dataclass, field
from pathlib import Path

import cv2
import numpy as np
import onnxruntime as ort
from PIL import Image

YOLOX_SIZE = 640
COCO_PERSON = 0


@dataclass
class Person:
    box: tuple[int, int, int, int]  # x, y, w, h
    source: str                     # "person+face", "person", "face only"
    score: float
    face: tuple[int, int, int, int] | None = None  # the matched face box, if any
    gender: str | None = None       # "male", "female", "unknown"; None when the split is off
    gender_score: float | None = None
    gender_reason: str | None = None  # why "unknown": no face / face too small / low confidence


@dataclass
class HeadcountResult:
    faces: list = field(default_factory=list)    # [(x, y, w, h, score)]
    bodies: list = field(default_factory=list)   # [(x, y, w, h, score)]
    people: list[Person] = field(default_factory=list)
    ignored: list = field(default_factory=list)  # detections dropped as mostly inside the stamp area
    nested: list[Person] = field(default_factory=list)  # person-only boxes dropped as duplicates

    @property
    def face_count(self) -> int:
        return len(self.faces)

    @property
    def body_count(self) -> int:
        return len(self.bodies)

    @property
    def combined_count(self) -> int:
        return len(self.people)

    def gender_count(self, gender: str) -> int:
        return sum(p.gender == gender for p in self.people)

    @property
    def has_gender(self) -> bool:
        return any(p.gender for p in self.people)

    @property
    def mean_score(self) -> float | None:
        scores = [f[4] for f in self.faces] + [b[4] for b in self.bodies]
        return round(float(np.mean(scores)), 2) if scores else None


Rect = tuple[int, int, int, int]  # x0, y0, x1, y1


class GenderClassifier:
    """Male / female from a face crop. Below `min_confidence`, or on a face too
    small to judge, the answer is "unknown"."""

    def __init__(self, cfg: dict, models_dir: Path):
        path = models_dir / cfg["model"]
        if not path.is_file():
            raise FileNotFoundError(f"Missing {path.name} in {models_dir}. Run: python download_models.py, then python export_gender_model.py")
        self.cfg = cfg
        self.net = ort.InferenceSession(str(path), providers=["CPUExecutionProvider"])
        self.labels = cfg["labels"]  # model output order

    def _crop(self, rgb: np.ndarray, face: tuple) -> np.ndarray:
        """Square crop around the face with a margin (hair and chin help), 224x224, scaled to [-1, 1]."""
        x, y, w, h = face
        side = max(w, h) * (1 + 2 * self.cfg["face_margin"])
        cx, cy = x + w / 2, y + h / 2
        H, W = rgb.shape[:2]
        x0, y0 = int(max(0, cx - side / 2)), int(max(0, cy - side / 2))
        x1, y1 = int(min(W, cx + side / 2)), int(min(H, cy + side / 2))
        crop = cv2.resize(rgb[y0:y1, x0:x1], (224, 224), interpolation=cv2.INTER_CUBIC)
        return (crop.astype(np.float32) / 255 - 0.5) / 0.5

    def _head(self, p: Person) -> tuple | None:
        """Where the head should be in a body box with no face found: top centre, a square
        `head_box_frac` of the box's smaller side. Used only with head_from_body on."""
        if p.face or p.source != "person" or not self.cfg.get("head_from_body"):
            return None
        x, y, w, h = p.box
        side = int(self.cfg["head_box_frac"] * min(w, h))
        return (int(x + w / 2 - side / 2), y, side, side) if side >= self.cfg["min_face_px"] else None

    def classify(self, rgb: np.ndarray, people: list[Person]) -> None:
        crops = {}
        for p in people:
            p.gender, p.gender_score = "unknown", None
            box = p.face or self._head(p)
            if box is None:
                p.gender_reason = "no face"
            elif min(box[2], box[3]) < self.cfg["min_face_px"]:
                p.gender_reason = "face too small"
            else:
                p.gender_reason, crops[id(p)] = None, box
        todo = [p for p in people if id(p) in crops]
        for i in range(0, len(todo), 16):
            batch = todo[i:i + 16]
            x = np.stack([self._crop(rgb, crops[id(p)]) for p in batch]).transpose(0, 3, 1, 2)
            logits = self.net.run(None, {self.net.get_inputs()[0].name: x})[0]
            e = np.exp(logits - logits.max(1, keepdims=True))
            prob = e / e.sum(1, keepdims=True)
            for p, pr in zip(batch, prob):
                k = int(pr.argmax())
                p.gender_score = round(float(pr[k]), 3)
                if pr[k] >= self.cfg["min_confidence"]:
                    p.gender = self.labels[k]
                else:
                    p.gender_reason = "low confidence"


class HeadcountDetector:
    def __init__(self, cfg: dict, models_dir: Path):
        self.cfg = cfg["checks"]["headcount"]
        face_model = models_dir / self.cfg["face_model"]
        person_model = models_dir / self.cfg["person_model"]
        missing = [p.name for p in (face_model, person_model) if not p.is_file()]
        if missing:
            raise FileNotFoundError(f"Missing model file(s) in {models_dir}: {missing}. Run: python download_models.py")
        self.face_net = cv2.FaceDetectorYN.create(str(face_model), "", (320, 320),
                                                  self.cfg["face_min_score"], 0.3, 5000)
        self.person_net = ort.InferenceSession(str(person_model), providers=["CPUExecutionProvider"])
        self.input_name = self.person_net.get_inputs()[0].name
        grids, strides = [], []
        for s in (8, 16, 32):
            n = YOLOX_SIZE // s
            yv, xv = np.meshgrid(np.arange(n), np.arange(n), indexing="ij")
            grids.append(np.stack((xv, yv), 2).reshape(-1, 2))
            strides.append(np.full((n * n, 1), s))
        self.grid, self.stride = np.concatenate(grids), np.concatenate(strides)
        g = self.cfg.get("gender") or {}
        self.gender = GenderClassifier(g, models_dir) if g.get("enabled") else None

    # ------------------------------------------------------------ stamp area

    def exclude_rects(self, size: tuple[int, int], stamp_text_box: Rect | None,
                      stamp_seen: bool = True) -> list[Rect]:
        """The stamp box and the map thumbnail to its left.

        Detections lying mostly inside these areas are ignored (see count()).
        When OCR located the stamp text we build the areas around it, so they
        follow the stamp in cropped or differently framed photos. When a stamp was
        seen but not located, the fixed fractions from config are used. When no stamp
        was seen at all (stamp_seen=False), nothing is excluded: on 15 Dec, 6 Swasti
        photos without a stamp lost people sitting in the usual stamp area (one: 23 detections).
        """
        w, h = size
        if stamp_text_box is None and not stamp_seen:
            return []
        if stamp_text_box is None:
            return [(int(r["left"] * w), int(r["top"] * h), int(r["right"] * w), int(r["bottom"] * h))
                    for r in self.cfg["exclude_regions"]]
        x0, y0, x1, y1 = stamp_text_box
        pad = int(0.02 * max(w, h))
        box = (max(0, x0 - pad), max(0, y0 - pad), min(w, x1 + pad), min(h, y1 + pad))
        # The map thumbnail is roughly square, as tall as the stamp box, just left of it.
        side = box[3] - box[1]
        thumb = (max(0, box[0] - int(side * 1.1)), box[1], box[0], box[3])
        return [box, thumb]

    # ------------------------------------------------------------ sideways photos

    def orientation_settings(self) -> dict:
        return {"enabled": True, "min_faces": 3, "factor": 2.0} | (self.cfg.get("orientation") or {})

    def orientation(self, img: Image.Image) -> int:
        """0, 90 or 270: the turn (np.rot90 direction) that makes the people upright.

        Some photos have the scene sideways while the GPS stamp is drawn upright (and EXIF has no
        rotation), so the detectors miss almost everyone. Faces are counted at 0, 90 and 270
        degrees (fast); a turned version wins only with at least `factor` times the faces and
        at least `min_faces`."""
        o = self.orientation_settings()
        if not o["enabled"]:
            return 0
        bgr = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)
        n = {a: len(self.detect_faces(np.ascontiguousarray(np.rot90(bgr, k=a // 90)))) for a in (0, 90, 270)}
        best = max((90, 270), key=lambda a: n[a])
        return best if n[best] >= max(o["min_faces"], o["factor"] * n[0]) else 0

    @staticmethod
    def turn(img: Image.Image, exclude: list[Rect], angle: int) -> tuple[Image.Image, list[Rect]]:
        """The photo turned by `angle`, with the excluded (stamp) areas greyed out first, so nothing
        in them can be counted after turning; the turned photo needs no exclude areas."""
        if angle == 0:
            return img, exclude
        arr = np.array(img).copy()
        for x0, y0, x1, y1 in exclude:
            arr[y0:y1, x0:x1] = 128
        return Image.fromarray(np.ascontiguousarray(np.rot90(arr, k=angle // 90))), []

    def count_photo(self, img: Image.Image, stamp_box: Rect | None, stamp_seen: bool = True,
                    angle: int | None = None) -> tuple[HeadcountResult, list[Rect], Image.Image, int]:
        """Exclude areas, orientation, count. Returns (result, exclude areas used, the image the boxes
        refer to (turned if needed; annotate this one), angle). Pass `angle` to skip the orientation check."""
        exclude = self.exclude_rects(img.size, stamp_box, stamp_seen)
        angle = self.orientation(img) if angle is None else angle
        used, exclude = self.turn(img, exclude, angle)
        return self.count(used, exclude), exclude, used, angle

    # ------------------------------------------------------------ detectors

    def detect_faces(self, bgr: np.ndarray) -> list:
        h, w = bgr.shape[:2]
        self.face_net.setInputSize((w, h))
        _, faces = self.face_net.detect(bgr)
        if faces is None:
            return []
        min_side = self.cfg["face_min_size_frac"] * max(w, h)
        return [(int(f[0]), int(f[1]), int(f[2]), int(f[3]), float(f[14]))
                for f in faces if min(f[2], f[3]) >= min_side]

    def _yolox(self, bgr: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
        h, w = bgr.shape[:2]
        r = min(YOLOX_SIZE / h, YOLOX_SIZE / w)
        padded = np.full((YOLOX_SIZE, YOLOX_SIZE, 3), 114, np.uint8)
        padded[:int(h * r), :int(w * r)] = cv2.resize(bgr, (int(w * r), int(h * r)))
        out = self.person_net.run(None, {self.input_name: padded.transpose(2, 0, 1)[None].astype(np.float32)})[0][0]
        xy = (out[:, :2] + self.grid) * self.stride / r
        wh = np.exp(out[:, 2:4]) * self.stride / r
        scores = out[:, 4] * out[:, 5 + COCO_PERSON]
        return np.c_[xy - wh / 2, wh], scores

    def detect_bodies(self, bgr: np.ndarray) -> list:
        h, w = bgr.shape[:2]
        th = self.cfg["person_min_score"]
        boxes, scores = self._yolox(bgr)
        all_boxes, all_scores = [boxes], [scores]

        n, ov = self.cfg["tiles"], self.cfg["tile_overlap"]
        if n > 1:
            tw, tht = int(w / (n - (n - 1) * ov)), int(h / (n - (n - 1) * ov))  # same as tile_starts()
            # A box this close to an inner tile edge is treated as cut. Box edges move a few
            # pixels when a tile is resized for the detector, so a fixed 4 px let half-people
            # (legs whose tile starts at the waist) through on 12 MP photos.
            m = self.cfg.get("tile_edge_margin", 0)
            ex, ey = max(4, m * tw), max(4, m * tht)
            for i in range(n):
                for j in range(n):
                    x0, y0 = min(int(j * tw * (1 - ov)), w - tw), min(int(i * tht * (1 - ov)), h - tht)
                    x1, y1 = x0 + tw, y0 + tht
                    b, s = self._yolox(bgr[y0:y1, x0:x1])
                    b[:, 0] += x0
                    b[:, 1] += y0
                    # People cut by an inner tile edge are half-people; the full
                    # image or a neighbouring tile sees them whole.
                    cut = np.zeros(len(b), bool)
                    if x0 > 0:
                        cut |= b[:, 0] <= x0 + ex
                    if y0 > 0:
                        cut |= b[:, 1] <= y0 + ey
                    if x1 < w:
                        cut |= b[:, 0] + b[:, 2] >= x1 - ex
                    if y1 < h:
                        cut |= b[:, 1] + b[:, 3] >= y1 - ey
                    all_boxes.append(b[~cut])
                    all_scores.append(s[~cut])

        boxes, scores = np.concatenate(all_boxes), np.concatenate(all_scores)
        keep = scores >= th
        boxes, scores = boxes[keep], scores[keep]
        idx = cv2.dnn.NMSBoxes(boxes.tolist(), scores.tolist(), th, self.cfg["person_nms_iou"])
        idx = np.array(idx).flatten() if len(idx) else []
        return [(int(boxes[i][0]), int(boxes[i][1]), int(boxes[i][2]), int(boxes[i][3]), float(scores[i])) for i in idx]

    # ------------------------------------------------------------ combine

    @staticmethod
    def combine(faces: list, bodies: list) -> list[Person]:
        """Pair each face with at most one person box; faces left over are extra people.

        Every (face, box) pair gets a cost: how far the face is from where a head
        should be, i.e. top-centre of the box. The cheapest pairs are matched
        first, across the whole photo, so crowded overlapping boxes don't steal
        each other's faces.
        """
        people = [Person(b[:4], "person", b[4]) for b in bodies]
        pairs = []
        for fi, f in enumerate(faces):
            cx, cy = f[0] + f[2] / 2, f[1] + f[3] / 2
            for bi, b in enumerate(bodies):
                m = 0.25 * f[3]
                if not (b[0] - m <= cx <= b[0] + b[2] + m and b[1] - m <= cy <= b[1] + b[3] + m):
                    continue
                head_x, head_y = b[0] + b[2] / 2, b[1] + 0.6 * f[3]
                cost = math.hypot(cx - head_x, cy - head_y) / max(b[2], f[2])
                pairs.append((cost, fi, bi))
        face_done, body_done = set(), set()
        for cost, fi, bi in sorted(pairs):
            if fi in face_done or bi in body_done or cost > 0.75:
                continue
            face_done.add(fi)
            body_done.add(bi)
            people[bi].source = "person+face"
            people[bi].face = tuple(faces[fi][:4])
        people += [Person(f[:4], "face only", f[4], face=tuple(f[:4])) for fi, f in enumerate(faces) if fi not in face_done]
        people.sort(key=lambda p: (p.box[1] // 80, p.box[0]))  # number roughly row by row
        return people

    @staticmethod
    def _inside_fraction(box: tuple, rects: list[Rect]) -> float:
        """Largest share of a detection box (x, y, w, h) lying inside any of the rects."""
        x, y, w, h = box[:4]
        area = max(1, w * h)
        best = 0.0
        for x0, y0, x1, y1 in rects:
            iw = max(0, min(x + w, x1) - max(x, x0))
            ih = max(0, min(y + h, y1) - max(y, y0))
            best = max(best, iw * ih / area)
        return best

    def count(self, img: Image.Image, exclude: list[Rect]) -> HeadcountResult:
        """Detect on the whole photo, then ignore detections mostly inside the stamp area.

        People sitting partly behind the stamp keep their box as long as most of
        it is outside; only boxes more than `exclude_overlap` inside are dropped.
        """
        bgr = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)
        limit = self.cfg["exclude_overlap"]
        faces, bodies, ignored = [], [], []
        for found, keep in ((self.detect_faces(bgr), faces), (self.detect_bodies(bgr), bodies)):
            for d in found:
                (ignored if self._inside_fraction(d, exclude) > limit else keep).append(d)
        people, nested = self.combine(faces, bodies), []
        if self.cfg.get("drop_nested_boxes"):
            people, nested = self.drop_nested(people, self.cfg["nested_box_overlap"])
        if self.cfg.get("drop_lower_body_fragments"):
            people, frags = self.drop_fragments(people, img.size)
            nested += frags
        if self.gender:
            self.gender.classify(np.array(img), people)
        return HeadcountResult(faces, bodies, people, ignored, nested)

    def tile_starts(self, w: int, h: int) -> tuple[list[int], list[int], int, int]:
        """Left and top edges of the N x N tiles, plus the tile width and height."""
        n, ov = self.cfg["tiles"], self.cfg["tile_overlap"]
        tw, tht = int(w / (n - (n - 1) * ov)), int(h / (n - (n - 1) * ov))
        xs = [min(int(j * tw * (1 - ov)), w - tw) for j in range(n)]
        ys = [min(int(i * tht * (1 - ov)), h - tht) for i in range(n)]
        return xs, ys, tw, tht

    def drop_fragments(self, people: list[Person], size: tuple[int, int]) -> tuple[list[Person], list[Person]]:
        """Drop lower-body fragments: a tile that starts at someone's waist sees only their legs
        and boxes them as a person. Dropped: a tall, narrow person-only box (no face) whose top lies on an inner
        tile's top edge AND that sits under someone already counted in the same column (their box
        or face starts clearly higher and overlaps it sideways). Both must hold, so real people
        near a tile edge are kept.
        """
        if self.cfg["tiles"] < 2:
            return people, []
        _, ys, _, tht = self.tile_starts(*size)
        near = self.cfg["fragment_edge_frac"] * tht
        need = self.cfg["fragment_x_overlap"]
        kept, dropped = list(people), []
        for p in people:
            if p.source != "person":
                continue
            x, y, w, h = p.box
            if h < self.cfg["fragment_min_aspect"] * w:  # legs are tall and narrow; a seated person
                continue                                # cut at the head is square or wide: keep
            if not any(y0 > 0 and abs(y - y0) <= near for y0 in ys):
                continue
            for o in kept:
                if o is p or o.box[1] > y - 0.25 * h:
                    continue
                ox, _, ow, _ = o.box
                if max(0, min(x + w, ox + ow) - max(x, ox)) >= need * min(w, ow):
                    kept.remove(p)
                    dropped.append(p)
                    break
        return kept, dropped

    @classmethod
    def drop_nested(cls, people: list[Person], limit: float) -> tuple[list[Person], list[Person]]:
        """Drop 'person only' boxes lying more than `limit` inside another kept person's box.

        Smallest boxes are judged first, so of two nested person-only boxes the
        inner one goes. Boxes with a face are never dropped.
        """
        kept = list(people)
        dropped = []
        for p in sorted((p for p in people if p.source == "person"), key=lambda p: p.box[2] * p.box[3]):
            others = [(o.box[0], o.box[1], o.box[0] + o.box[2], o.box[1] + o.box[3]) for o in kept if o is not p]
            if cls._inside_fraction(p.box, others) > limit:
                kept.remove(p)
                dropped.append(p)
        return kept, dropped

    # ------------------------------------------------------------ annotation

    def annotate(self, img: Image.Image, res: HeadcountResult, exclude: list[Rect], header: str, out: Path) -> None:
        vis = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)
        h, w = vis.shape[:2]
        scale = max(w, h) / 1600
        thick = max(2, int(2 * scale))

        for x0, y0, x1, y1 in exclude:  # outline only, so people behind the stamp stay visible
            cv2.rectangle(vis, (x0, y0), (x1, y1), (160, 160, 160), thick)
            cv2.putText(vis, f"stamp area: boxes >{int(100 * self.cfg['exclude_overlap'])}% inside ignored",
                        (x0 + 6, y0 - int(8 * scale)), cv2.FONT_HERSHEY_SIMPLEX, 0.6 * scale, (160, 160, 160), thick)
        for d in res.ignored:  # thin grey: detections dropped as mostly inside the stamp area
            cv2.rectangle(vis, (d[0], d[1]), (d[0] + d[2], d[1] + d[3]), (160, 160, 160), 1)
        for p in res.nested:  # thin orange with "dup": person-only boxes dropped as duplicates
            x, y, bw, bh = p.box
            cv2.rectangle(vis, (x, y), (x + bw, y + bh), (0, 200, 255), 1)
            cv2.putText(vis, "dup", (x + 3, y + int(18 * scale)), cv2.FONT_HERSHEY_SIMPLEX, 0.5 * scale,
                        (0, 200, 255), 1)

        for f in res.faces:  # thin cyan: every face the face detector saw
            cv2.rectangle(vis, (f[0], f[1]), (f[0] + f[2], f[1] + f[3]), (255, 255, 0), 1)

        colours = {"person+face": (0, 200, 0), "person": (0, 200, 255), "face only": (255, 0, 255)}
        for n, p in enumerate(res.people, start=1):
            x, y, bw, bh = p.box
            c = colours[p.source]
            cv2.rectangle(vis, (x, y), (x + bw, y + bh), c, thick)
            label = str(n) + {"male": " M", "female": " F", "unknown": " ?"}.get(p.gender, "")
            fs = 0.7 * scale
            (tw, tht), _ = cv2.getTextSize(label, cv2.FONT_HERSHEY_SIMPLEX, fs, thick)
            cv2.rectangle(vis, (x, y), (x + tw + 6, y + tht + 8), c, -1)
            cv2.putText(vis, label, (x + 3, y + tht + 4), cv2.FONT_HERSHEY_SIMPLEX, fs, (0, 0, 0), thick)

        bar_h = int(70 * scale)
        bar = np.full((bar_h, w, 3), 32, np.uint8)
        cv2.putText(bar, header, (10, int(28 * scale)), cv2.FONT_HERSHEY_SIMPLEX, 0.75 * scale, (255, 255, 255), thick)
        cv2.putText(bar, "green = person+face   orange = person only   magenta = face only   cyan = face   "
                         "grey = ignored (in stamp area)   thin orange 'dup' = dropped duplicate or leg-only box"
                         + ("   M / F / ? = male / female / unknown (estimate)" if res.has_gender else ""),
                    (10, int(58 * scale)), cv2.FONT_HERSHEY_SIMPLEX, 0.55 * scale, (200, 200, 200), 1)
        vis = np.vstack([bar, vis])

        out.parent.mkdir(parents=True, exist_ok=True)
        ok, buf = cv2.imencode(".jpg", vis, [cv2.IMWRITE_JPEG_QUALITY, 88])
        buf.tofile(str(out))  # tofile handles non-ASCII Windows paths
