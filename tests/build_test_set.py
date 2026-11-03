"""Build a test set from the sample photos and run the checker on it.

Creates tests/data/ with:
  - exact, resized, recompressed and cropped copies (duplicate check)
  - a copy whose stamp was edited: weekday, time and latitude changed
    (weekday, time and plus code checks)
  - two copies with phone-style EXIF: one consistent with the stamp, one with a
    different time and GPS, editing software and no app marker (EXIF check)
  - a records file with an extra batch that matches Class-6 (date, PIN, 22
    learners + 1 trainer = 23 people), so the PASS path is exercised
  - a manifest that also covers: no batch, unknown batch, missing file
  - a SYNTHETIC PIN directory in the data.gov.in column layout (made-up
    office names and coordinates, for testing the distance check only; never
    use it for real checks)

Then runs check_photos.py; the report goes to reports/photo_check_test.xlsx.

    python tests/build_test_set.py
"""

import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
DATA = Path(__file__).resolve().parent / "data"
PHOTOS = DATA / "photos"
C6 = SAMPLES / "Class-6-A-B_August-25-2026.jpeg"
C7 = SAMPLES / "Class-7-A-B_August-19-2026.jpeg"


def tamper_stamp(src: Path, dst: Path) -> None:
    """Repaint the Lat/Long and date lines of the Class-6 stamp with edited values."""
    im = Image.open(src).convert("RGB")
    d = ImageDraw.Draw(im)
    font = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 38)
    bg = im.getpixel((1400, 1060))  # stamp box background next to the text
    for (x0, y0, x1, y1), text in [
        ((510, 1052, 1180, 1100), "Lat 12.970779° Long 78.059266°"),          # +0.1° latitude (~11 km)
        ((510, 1098, 1400, 1146), "Monday, 25/08/2026 09:40 PM GMT +05:30"),  # wrong weekday, 21:40
    ]:
        d.rectangle((x0, y0, x1, y1), fill=bg)
        d.text((x0 + 4, y0 + 2), text, fill=(255, 255, 255), font=font)
    im.save(dst, quality=92)


def build_records(dst: Path) -> None:
    wb = openpyxl.load_workbook(SAMPLES / "DA_Format_FY26-27.xlsx")
    ws = wb["Digital Awareness"]
    header = [str(c.value).strip() if c.value else "" for c in ws[1]]
    col = {name: header.index(name) + 1 for name in
           ["Batch Number", "Date of Training", "PIN Code", "Panchayat", "Name of the  Trainer", "First Name"]}
    start = ws.max_row + 1
    for i in range(22):
        r = start + i
        ws.cell(r, col["Batch Number"], "TEST-KA-MATCH")
        ws.cell(r, col["Date of Training"], datetime(2026, 8, 25))
        ws.cell(r, col["PIN Code"], 563139)
        ws.cell(r, col["Panchayat"], "Dinnahalli (test)")
        ws.cell(r, col["Name of the  Trainer"], "Test Trainer")
        ws.cell(r, col["First Name"], f"Learner {i + 1}")
    wb.save(dst)


PIN_HEADER = ("circlename,regionname,divisionname,officename,pincode,officetype,delivery,"
              "district,statename,latitude,longitude\n")
# SYNTHETIC rows. Each PIN exercises one case of the distance check.
PIN_ROWS = [
    # 563139 matches the Class-6 stamp (12.870779, 78.059266): nearest office ~0.7 km -> PASS.
    # Also one row without coordinates, one with lat/long swapped, one far-off outlier.
    ("Test Office A", "563139", "12.8750", "78.0550"),
    ("Test Office B", "563139", "12.8600", "78.0700"),
    ("Test Office C", "563139", "NA", "NA"),
    ("Test Office D", "563139", "78.0600", "12.8800"),   # swapped columns
    ("Test Office E", "563139", "13.9000", "77.0000"),   # ~160 km away: data error
    ("Test Office F", "563130", "12.9500", "77.9600"),   # Class-7 stamp PIN
    ("Test Office G", "636701", "12.1300", "78.1600"),   # TN-DPI-DPI-001: ~90 km from Class-7 -> FLAG
    ("Test Office H", "605102", "NA", "NA"),             # TN-VPM-KDM-001: no coordinates -> FLAG
    ("Test Office I", "673577", "11.4500", "76.1300"),   # KL-WYD-KLP-001: offices spread ~28 km -> FLAG
    ("Test Office J", "673577", "11.7000", "76.1300"),
    ("Test Office K", "673577", "11.9500", "76.1300"),
    # 673122 (KL-WYD-KLP-002) deliberately absent -> "not in directory" FLAG.
]


def build_pin_directory(dst: Path) -> None:
    with open(dst, "w", encoding="utf-8", newline="") as f:
        f.write(PIN_HEADER)
        for name, pin, lat, lon in PIN_ROWS:
            f.write(f"TEST,TEST,TEST,{name},{pin},BO,Delivery,TEST,TEST,{lat},{lon}\n")


def with_exif(src: Path, dst: Path, taken: str, lat: float, lon: float, model: str, software: str = "") -> None:
    """Copy of a photo with phone-style EXIF (capture time, offset, GPS, camera)."""
    from PIL.TiffImagePlugin import IFDRational

    def dms(v):
        v = abs(v)
        d, m = int(v), int((v - int(v)) * 60)
        return (IFDRational(d, 1), IFDRational(m, 1), IFDRational(round(((v - d) * 60 - m) * 60 * 1000), 1000))

    im = Image.open(src)
    exif = Image.Exif()
    exif[0x0110] = model
    if software:
        exif[0x0131] = software
    sub = exif.get_ifd(0x8769)
    sub[0x9003] = taken
    sub[0x9011] = "+05:30"
    gps = exif.get_ifd(0x8825)
    gps.update({1: "N" if lat >= 0 else "S", 2: dms(lat), 3: "E" if lon >= 0 else "W", 4: dms(lon)})
    im.save(dst, quality=92, exif=exif)


def main():
    PHOTOS.mkdir(parents=True, exist_ok=True)
    for old in list(PHOTOS.iterdir()) + [p for p in DATA.glob("*") if p.is_file()]:
        old.unlink()  # rebuild our own files; leave tests/data/synthetic (benchmark) alone

    shutil.copy(C6, PHOTOS / C6.name)
    shutil.copy(C7, PHOTOS / C7.name)
    shutil.copy(C6, PHOTOS / "copy_exact_class6.jpeg")
    im = Image.open(C6)
    w, h = im.size
    im.resize((w // 2, h // 2)).save(PHOTOS / "copy_resized_class6.jpg", quality=80)
    im.save(PHOTOS / "copy_recompressed_class6.jpg", quality=40)
    im.crop((int(w * .1), int(h * .05), int(w * .95), int(h * .9))).save(PHOTOS / "copy_cropped_class6.jpg", quality=90)
    Image.open(C7).crop((0, 0, int(w * .8), int(h * .8))).save(PHOTOS / "copy_cropped_heavy_class7.jpg")
    Image.open(C7).crop((0, 0, w, int(h * .62))).save(PHOTOS / "no_stamp_class7.jpg")  # cut above the stamp
    tamper_stamp(C6, PHOTOS / "tampered_stamp_class6.jpg")
    # Stamp on Class-6 reads 25/08/2026 11:12 AM at 12.870779, 78.059266.
    with_exif(C6, PHOTOS / "exif_match_class6.jpg", "2026:08:25 11:12:41", 12.870779, 78.059266,
              "Test Phone :: Captured by - GPS Map Camera")
    with_exif(C6, PHOTOS / "exif_mismatch_class6.jpg", "2026:08:25 15:40:00", 12.915, 78.059266,
              "Test Phone", software="Snapseed 2.0")  # 4.5 h later, ~5 km north, edited, no app marker

    build_records(DATA / "records_test.xlsx")
    build_pin_directory(DATA / "pincode_SYNTHETIC_test.csv")

    (DATA / "manifest_test.csv").write_text(
        "photo_file,batch_number\n"
        f"{C6.name},TEST-KA-MATCH\n"
        f"{C7.name},TN-DPI-DPI-001\n"
        "copy_exact_class6.jpeg,KL-WYD-KLP-001\n"
        "copy_resized_class6.jpg,KL-WYD-KLP-002\n"
        "copy_recompressed_class6.jpg,\n"
        "copy_cropped_class6.jpg,NO-SUCH-BATCH\n"
        "copy_cropped_heavy_class7.jpg,TN-VPM-KDM-001\n"
        "tampered_stamp_class6.jpg,TEST-KA-MATCH\n"
        "exif_match_class6.jpg,TEST-KA-MATCH\n"
        "exif_mismatch_class6.jpg,TEST-KA-MATCH\n"
        "no_stamp_class7.jpg,TN-DPI-DPI-001\n"
        "missing_photo.jpg,TN-VPM-KDM-001\n", encoding="utf-8")

    subprocess.run([sys.executable, str(ROOT / "check_photos.py"),
                    "--photos-dir", str(PHOTOS),
                    "--records", str(DATA / "records_test.xlsx"),
                    "--pin-directory", str(DATA / "pincode_SYNTHETIC_test.csv"),
                    "--index", str(DATA / "test_index.sqlite"),  # fresh each build; never the real index
                    "--manifest", str(DATA / "manifest_test.csv"),
                    "--out", "photo_check_test.xlsx"], check=True)


if __name__ == "__main__":
    main()
