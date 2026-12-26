"""Contact sheet of fetched photo candidates, for reviewing them by eye.

Each row is a place; each thumbnail is numbered in photos.json order, with W for photos
from the place's website and C for Wikimedia Commons. Dropped photos (photos_review.json)
are crossed out.

Usage: .venv/bin/python scripts/contact_sheet.py trips/<trip> out.jpg [id,id,...]
"""
import json
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

trip_dir, out = Path(sys.argv[1]), sys.argv[2]
photos = json.loads((trip_dir / "photos.json").read_text())
review_path = trip_dir / "photos_review.json"
review = json.loads(review_path.read_text()) if review_path.exists() else {}
ids = sys.argv[3].split(",") if len(sys.argv) > 3 else list(photos)
TW, TH, LW = 132, 88, 130
rows = [i for i in ids if i in photos]
COLS = max([10] + [len(photos[i]) for i in rows])
sheet = Image.new("RGB", (LW + COLS * (TW + 3), len(rows) * (TH + 3) + 3), "white")
d = ImageDraw.Draw(sheet)
try:
    font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial.ttf", 12)
    big = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Bold.ttf", 13)
except OSError:
    font = big = ImageFont.load_default()
for r, pid in enumerate(rows):
    y = 3 + r * (TH + 3)
    drop = set(review.get(pid, {}).get("drop", []))
    d.text((4, y + 3), pid, fill="black", font=big)
    d.text((4, y + 20), f"{len(photos[pid])} found", fill="gray", font=font)
    for c, ph in enumerate(photos[pid][:COLS]):
        im = Image.open(trip_dir / ph["src"]).convert("RGB")
        im.thumbnail((TW, TH))
        x = LW + c * (TW + 3)
        sheet.paste(im, (x, y))
        tag = f"{c + 1}{'C' if 'Commons' in ph['credit'] else 'W'}"
        d.rectangle((x, y, x + 26, y + 15), fill="black")
        d.text((x + 3, y + 1), tag, fill="yellow", font=big)
        if ph["id"] in drop:
            d.line((x, y, x + im.width, y + im.height), fill="red", width=4)
            d.line((x, y + im.height, x + im.width, y), fill="red", width=4)
sheet.save(out, quality=85)
print(out, sheet.size, len(rows), "places")
