"""Record photo review decisions, by the numbers shown on the contact sheet.

  place=ok          approve all of this place's photos
  place=-2,5,7      approve, leaving out photos 2, 5 and 7
  place=+3,1,4      approve, showing only 3, 1 and 4, in that order
  place=none        approve no photos (the callout shows text only)

Usage: .venv/bin/python scripts/review_photos.py trips/<trip> castro=-2,3 faro=ok ...
"""
import json
import sys
from pathlib import Path

trip_dir = Path(sys.argv[1])
photos = json.loads((trip_dir / "photos.json").read_text())
path = trip_dir / "photos_review.json"
review = json.loads(path.read_text()) if path.exists() else {}

for arg in sys.argv[2:]:
    pid, spec = arg.split("=", 1)
    lst = photos[pid]
    ids = [ph["id"] for ph in lst]
    if spec == "ok":
        review[pid] = {"drop": []}
    elif spec == "none":
        review[pid] = {"drop": ids}
    elif spec.startswith("-"):
        nums = [int(n) for n in spec[1:].split(",")]
        review[pid] = {"drop": [ids[n - 1] for n in nums]}
    elif spec.startswith("+"):
        nums = [int(n) for n in spec[1:].split(",")]
        review[pid] = {"drop": [i for i in ids if i not in {ids[n - 1] for n in nums}], "order": [ids[n - 1] for n in nums]}
    else:
        sys.exit(f"bad spec: {arg}")
    kept = len(ids) - len(review[pid]["drop"])
    print(f"{pid}: {kept} kept")

path.write_text(json.dumps(review, indent=1, sort_keys=True))
