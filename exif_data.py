"""Read the EXIF fields the checker cross-checks against the printed stamp.

Photos straight from the phone keep EXIF (capture time, GPS, camera). Photos
forwarded through WhatsApp usually have it stripped, so "no EXIF" is normal and
not suspicious on its own.
"""

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from PIL import Image

EXIF_IFD, GPS_IFD = 0x8769, 0x8825
TAG_MAKE, TAG_MODEL, TAG_SOFTWARE, TAG_DATETIME, TAG_DESCRIPTION = 0x010F, 0x0110, 0x0131, 0x0132, 0x010E
TAG_DATETIME_ORIGINAL, TAG_OFFSET_ORIGINAL = 0x9003, 0x9011


@dataclass
class ExifInfo:
    present: bool = False
    taken_at: datetime | None = None
    offset: str | None = None          # e.g. "+05:30"
    latitude: float | None = None
    longitude: float | None = None
    camera: str = ""
    software: str = ""
    text: str = ""                     # all text tags joined, for marker / editor searches

    @property
    def has_gps(self) -> bool:
        return self.latitude is not None and self.longitude is not None


def _dms_to_degrees(dms, ref) -> float | None:
    try:
        d, m, s = (float(x) for x in dms)
    except (TypeError, ValueError, ZeroDivisionError):
        return None
    value = d + m / 60 + s / 3600
    return -value if str(ref).upper() in ("S", "W") else value


def _text(value) -> str:
    if isinstance(value, bytes):
        value = value.decode("utf-8", errors="ignore")
    return str(value).strip("\x00 ").strip() if value is not None else ""


def read_exif(path: Path) -> ExifInfo:
    try:
        with Image.open(path) as im:
            exif = im.getexif()
            sub = exif.get_ifd(EXIF_IFD)
            gps = exif.get_ifd(GPS_IFD)
    except Exception:
        return ExifInfo()
    info = ExifInfo(present=bool(exif) or bool(sub) or bool(gps))
    if not info.present:
        return info

    raw_time = _text(sub.get(TAG_DATETIME_ORIGINAL) or exif.get(TAG_DATETIME))
    try:
        info.taken_at = datetime.strptime(raw_time, "%Y:%m:%d %H:%M:%S")
    except ValueError:
        pass
    info.offset = _text(sub.get(TAG_OFFSET_ORIGINAL)) or None
    if gps.get(2) and gps.get(4):
        info.latitude = _dms_to_degrees(gps[2], gps.get(1))
        info.longitude = _dms_to_degrees(gps[4], gps.get(3))
    info.camera = " ".join(t for t in (_text(exif.get(TAG_MAKE)), _text(exif.get(TAG_MODEL))) if t)
    info.software = _text(exif.get(TAG_SOFTWARE))
    info.text = " | ".join(t for t in (info.camera, info.software, _text(exif.get(TAG_DESCRIPTION))) if t)
    return info
