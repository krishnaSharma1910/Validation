"""Local lookup of PIN code -> coordinates from India Post's PIN code directory.

Source: "All India Pincode Directory" with latitude/longitude, published by the
Department of Posts on data.gov.in (CSV). Download it once and point
paths.pin_directory in config.yaml at it. No online lookups happen at run time.

Each PIN usually covers several post offices (a head/sub office and its
village branch offices), each with its own coordinates; some rows have none
("NA") and a few are plainly wrong (swapped or far away). This module keeps
the usable ones and reports how consistent they are.
"""

import csv
import math
import statistics
from dataclasses import dataclass
from pathlib import Path

# India's bounding box, used to reject junk coordinates.
LAT_RANGE, LON_RANGE = (6.0, 37.5), (68.0, 97.5)

# Column names vary between releases of the file; match any of these (case-insensitive).
ALIASES = {
    "pin": ["pincode", "pin code", "pin"],
    "office": ["officename", "office name", "office_name", "postofficename"],
    "lat": ["latitude", "lat"],
    "lon": ["longitude", "long", "lon", "lng"],
}


def distance_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    p1, p2 = math.radians(lat1), math.radians(lat2)
    a = (math.sin((p2 - p1) / 2) ** 2
         + math.cos(p1) * math.cos(p2) * math.sin(math.radians(lon2 - lon1) / 2) ** 2)
    return 2 * 6371.0 * math.asin(math.sqrt(a))


@dataclass
class Office:
    name: str
    lat: float
    lon: float


@dataclass
class PinLocation:
    pin: str
    offices_listed: int          # rows for this PIN in the directory
    offices: list[Office]        # rows with usable coordinates, outliers removed
    outliers: list[Office]       # usable coordinates but far from the rest
    lat: float | None = None     # median of the usable offices
    lon: float | None = None
    spread_km: float = 0.0       # furthest usable office from the median point

    def nearest(self, lat: float, lon: float) -> tuple[Office, float] | None:
        if not self.offices:
            return None
        return min(((o, distance_km(lat, lon, o.lat, o.lon)) for o in self.offices), key=lambda t: t[1])


def _parse_coord(value: str | None) -> float | None:
    try:
        v = float(str(value).strip())
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) else None


class PinDirectory:
    def __init__(self, path: Path, outlier_km: float):
        self.path = path
        self.outlier_km = outlier_km
        self._rows: dict[str, list[tuple[str, float | None, float | None]]] = {}
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
            reader = csv.DictReader(f)
            cols = {k.strip().lower(): k for k in (reader.fieldnames or [])}
            pick = {}
            for key, names in ALIASES.items():
                pick[key] = next((cols[n] for n in names if n in cols), None)
            missing = [k for k in ("pin", "lat", "lon") if pick[k] is None]
            if missing:
                raise ValueError(f"{path.name}: can't find column(s) for {missing}. "
                                 f"Columns in file: {reader.fieldnames}")
            for row in reader:
                pin = "".join(ch for ch in str(row[pick["pin"]]) if ch.isdigit())
                if len(pin) != 6:
                    continue
                name = row[pick["office"]].strip() if pick["office"] else ""
                self._rows.setdefault(pin, []).append(
                    (name, _parse_coord(row[pick["lat"]]), _parse_coord(row[pick["lon"]])))
        self._cache: dict[str, PinLocation | None] = {}

    def __len__(self) -> int:
        return len(self._rows)

    def lookup(self, pin: str | None) -> PinLocation | None:
        """None if the PIN is not in the directory at all."""
        if not pin:
            return None
        if pin not in self._cache:
            self._cache[pin] = self._build(pin)
        return self._cache[pin]

    def _build(self, pin: str) -> PinLocation | None:
        rows = self._rows.get(pin)
        if rows is None:
            return None
        usable = []
        for name, lat, lon in rows:
            if lat is None or lon is None:
                continue
            if LON_RANGE[0] <= lat <= LON_RANGE[1] and LAT_RANGE[0] <= lon <= LAT_RANGE[1]:
                lat, lon = lon, lat  # columns swapped in this row
            if LAT_RANGE[0] <= lat <= LAT_RANGE[1] and LON_RANGE[0] <= lon <= LON_RANGE[1]:
                usable.append(Office(name, lat, lon))
        loc = PinLocation(pin, len(rows), [], [])
        if not usable:
            return loc
        mlat = statistics.median(o.lat for o in usable)
        mlon = statistics.median(o.lon for o in usable)
        for o in usable:
            (loc.offices if distance_km(mlat, mlon, o.lat, o.lon) <= self.outlier_km else loc.outliers).append(o)
        if not loc.offices:  # everything disagrees; keep them all and let the spread show it
            loc.offices, loc.outliers = usable, []
        loc.lat = statistics.median(o.lat for o in loc.offices)
        loc.lon = statistics.median(o.lon for o in loc.offices)
        loc.spread_km = max(distance_km(loc.lat, loc.lon, o.lat, o.lon) for o in loc.offices)
        return loc
