"""Compute driving routes for each day of a trip with the public OSRM router.

Reads  trips/<trip>/trip.json + geocache.json
Writes trips/<trip>/routes.json: one entry per day that has a "drive" list,
       with distance (km), duration (min), per-leg breakdown and a simplified
       GeoJSON LineString for the map.

OSRM's car profile tends to run a little fast for real traffic, so the sheet
pads its times (see build.py). Re-run after changing a day's "drive" stops.

Usage: .venv/bin/python scripts/routes.py trips/2027-02-basque-country
"""

import json
import sys
import time
import urllib.request
from pathlib import Path

OSRM = "https://router.project-osrm.org/route/v1/driving/"
UA = "travels-trip-planner/1.0 (personal itinerary map)"


def coords_for(trip, cache):
    out = {}
    for p in trip["places"]:
        if "lat" in p:
            out[p["id"]] = (p["lat"], p["lon"])
        else:
            hit = cache.get(p.get("q") or p["name"])
            if hit:
                out[p["id"]] = (hit["lat"], hit["lon"])
    return out


def perp_dist(p, a, b):
    (x, y), (x1, y1), (x2, y2) = p, a, b
    dx, dy = x2 - x1, y2 - y1
    if dx == dy == 0:
        return ((x - x1) ** 2 + (y - y1) ** 2) ** 0.5
    t = max(0, min(1, ((x - x1) * dx + (y - y1) * dy) / (dx * dx + dy * dy)))
    return ((x - (x1 + t * dx)) ** 2 + (y - (y1 + t * dy)) ** 2) ** 0.5


def simplify(points, tol=0.00025):
    """Douglas-Peucker on lon/lat pairs (tol in degrees, ~20-25 m here)."""
    if len(points) < 3:
        return points
    keep = [False] * len(points)
    keep[0] = keep[-1] = True
    stack = [(0, len(points) - 1)]
    while stack:
        s, e = stack.pop()
        best, idx = 0.0, None
        for i in range(s + 1, e):
            d = perp_dist(points[i], points[s], points[e])
            if d > best:
                best, idx = d, i
        if idx is not None and best > tol:
            keep[idx] = True
            stack += [(s, idx), (idx, e)]
    return [[round(x, 5), round(y, 5)] for (x, y), k in zip(points, keep) if k]


def route(stops):
    path = ";".join(f"{lon},{lat}" for lat, lon in stops)
    url = f"{OSRM}{path}?overview=full&geometries=geojson&steps=false"
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.load(resp)
    if data.get("code") != "Ok":
        raise RuntimeError(data)
    return data["routes"][0]


def main(trip_dir: str) -> None:
    trip_dir = Path(trip_dir)
    trip = json.loads((trip_dir / "trip.json").read_text())
    cache = json.loads((trip_dir / "geocache.json").read_text())
    coords = coords_for(trip, cache)

    out = {}
    for day in trip["days"]:
        stops = day.get("drive")
        if not stops:
            continue
        missing = [s for s in stops if s not in coords]
        if missing:
            sys.exit(f"{day['date']}: no coordinates for {missing}")
        r = route([coords[s] for s in stops])
        time.sleep(1.1)
        legs = [
            {"from": stops[i], "to": stops[i + 1], "km": round(l["distance"] / 1000, 1), "min": round(l["duration"] / 60)}
            for i, l in enumerate(r["legs"])
        ]
        out[day["date"]] = {
            "km": round(r["distance"] / 1000, 1),
            "min": round(r["duration"] / 60),
            "legs": legs,
            "geometry": {"type": "LineString", "coordinates": simplify(r["geometry"]["coordinates"])},
        }
        print(f"{day['date']}  {out[day['date']]['km']:>6} km  {out[day['date']]['min']:>4} min  {' > '.join(stops)}")

    (trip_dir / "routes.json").write_text(json.dumps(out, separators=(",", ":")))


if __name__ == "__main__":
    main(sys.argv[1])
