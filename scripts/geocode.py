"""Geocode a trip's places with OpenStreetMap Nominatim.

Reads  trips/<trip>/trip.json  (the "places" list: id, name, q, optional lat/lon)
Writes trips/<trip>/geocache.json, keyed by query, so re-runs only look up new places.

Places that already carry lat/lon in trip.json are left alone (manual override).
Nominatim's usage policy: max 1 request/second and an identifying User-Agent.

Usage: .venv/bin/python scripts/geocode.py trips/2027-02-basque-country
"""

import json
import sys
import time
import urllib.parse
import urllib.request
from pathlib import Path

UA = "travels-trip-planner/1.0 (personal itinerary map)"
ENDPOINT = "https://nominatim.openstreetmap.org/search"


def lookup(query: str):
    params = urllib.parse.urlencode({"q": query, "format": "jsonv2", "limit": 1})
    req = urllib.request.Request(f"{ENDPOINT}?{params}", headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=20) as resp:
        hits = json.load(resp)
    if not hits:
        return None
    h = hits[0]
    return {"lat": round(float(h["lat"]), 6), "lon": round(float(h["lon"]), 6), "match": h.get("display_name", "")}


def main(trip_dir: str) -> None:
    trip_dir = Path(trip_dir)
    trip = json.loads((trip_dir / "trip.json").read_text())
    cache_path = trip_dir / "geocache.json"
    cache = json.loads(cache_path.read_text()) if cache_path.exists() else {}

    missing = []
    for p in trip["places"]:
        if "lat" in p and "lon" in p:
            continue
        q = p.get("q") or p["name"]
        if q in cache:
            continue
        time.sleep(1.1)
        hit = lookup(q)
        cache[q] = hit
        status = f"{hit['lat']:.4f},{hit['lon']:.4f}  {hit['match'][:90]}" if hit else "NOT FOUND"
        print(f"{p['id']:<22} {status}")
        if not hit:
            missing.append(p["id"])

    cache_path.write_text(json.dumps(cache, indent=1, ensure_ascii=False))
    if missing:
        print("\nNot found (add lat/lon by hand in trip.json):", ", ".join(missing))


if __name__ == "__main__":
    main(sys.argv[1])
