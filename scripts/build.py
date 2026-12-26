"""Merge a trip's itinerary, coordinates and routes into the files the map and sheet use.

Reads  trips/<trip>/trip.json, geocache.json, routes.json
Writes trips/<trip>/data.json  (loaded by the localhost map page)
       trips/<trip>/<trip>.kml (import into Google My Maps for the phone)

Usage: .venv/bin/python scripts/build.py trips/2027-02-basque-country
"""

import json
import shutil
import sys
from datetime import date
from pathlib import Path
from urllib.parse import quote
from xml.sax.saxutils import escape

# OSRM's car profile runs fast for real roads with traffic and parking; pad it.
DRIVE_PAD = 1.15


def fmt_minutes(m: float) -> str:
    m = int(round(m / 5.0) * 5)
    h, mm = divmod(m, 60)
    if h and mm:
        return f"{h}h {mm:02d}m"
    return f"{h}h" if h else f"{mm}m"


def gmaps_dir(points):
    """Google Maps driving directions through a list of (lat, lon)."""
    o, d = points[0], points[-1]
    url = (
        "https://www.google.com/maps/dir/?api=1&travelmode=driving"
        f"&origin={o[0]},{o[1]}&destination={d[0]},{d[1]}"
    )
    if len(points) > 2:
        url += "&waypoints=" + quote("|".join(f"{lat},{lon}" for lat, lon in points[1:-1]), safe=",")
    return url


def gmaps_place(name, city, lat, lon):
    return "https://www.google.com/maps/search/?api=1&query=" + quote(f"{name}, {city}") if city else (
        f"https://www.google.com/maps/search/?api=1&query={lat},{lon}"
    )


def publish_photo(trip_dir, pid, ph):
    """A photo as the page uses it. Wikimedia Commons photos are openly licensed: copy them into
    img/ (committed, credited on the page). Photos from a place's own website stay theirs: the
    page loads them from the website rather than from a copy here."""
    out = {k: ph[k] for k in ("credit", "license", "link")}
    if "Wikimedia Commons" not in ph["credit"]:
        out["src"] = ph["from"]
        return out
    src = trip_dir / "photos" / pid / ph["src"].split("/")[-1]
    dest = trip_dir / "img" / pid / src.name
    if src.exists() and not dest.exists():
        dest.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(src, dest)
    out["src"] = f"img/{pid}/{src.name}"
    return out


def main(trip_dir: str) -> None:
    trip_dir = Path(trip_dir)
    trip = json.loads((trip_dir / "trip.json").read_text())
    cache = json.loads((trip_dir / "geocache.json").read_text())
    routes = json.loads((trip_dir / "routes.json").read_text()) if (trip_dir / "routes.json").exists() else {}
    photos = json.loads((trip_dir / "photos.json").read_text()) if (trip_dir / "photos.json").exists() else {}
    # Only photos that were looked at make it to the page: photos_review.json lists, per place,
    # the ones to leave out ({"drop": [id, …]}); places without an entry get none yet.
    review = json.loads((trip_dir / "photos_review.json").read_text()) if (trip_dir / "photos_review.json").exists() else {}

    places = {}
    for p in trip["places"]:
        if "lat" not in p:
            hit = cache.get(p.get("q") or p["name"])
            if not hit:
                sys.exit(f"no coordinates for place {p['id']}; run geocode.py or set lat/lon")
            p["lat"], p["lon"] = hit["lat"], hit["lon"]
        p.pop("q", None)
        p["maps"] = gmaps_place(p["name"], p.get("city", ""), p["lat"], p["lon"])
        p["days"] = []
        # trip.json's "photos" holds overrides for photos.py; the page gets the reviewed list.
        rv = review.get(p["id"])
        keep = [ph for ph in photos.get(p["id"], []) if rv is not None and ph["id"] not in rv.get("drop", [])]
        if rv and rv.get("order"):
            keep.sort(key=lambda ph: rv["order"].index(ph["id"]) if ph["id"] in rv["order"] else 99)
        p["photos"] = [publish_photo(trip_dir, p["id"], ph) for ph in keep[: 4 if p.get("optional") else 6]]
        places[p["id"]] = p

    bookings = {b["id"]: b for b in trip.get("bookings", [])}

    def check_ref(kind, ref, where):
        table = places if kind == "place" else bookings
        if ref and ref not in table:
            sys.exit(f"{where}: unknown {kind} '{ref}'")

    for day in trip["days"]:
        d = date.fromisoformat(day["date"])
        day["dow"] = d.strftime("%a")
        day["label"] = d.strftime("%a %-d %b")
        for it in day.get("items", []):
            check_ref("place", it.get("place"), day["date"])
            check_ref("booking", it.get("booking"), day["date"])
            # A meal can list a few suggestions ("options") instead of one place; pick one later.
            opts = it.get("options", [])
            for pid in opts:
                check_ref("place", pid, day["date"] + " options")
            for pid in [it.get("place"), *opts]:
                if not pid:
                    continue
                if places[pid].get("optional"):
                    sys.exit(f"{day['date']}: '{pid}' is on the plan, so it can't be optional")
                if day["date"] not in places[pid]["days"]:
                    places[pid]["days"].append(day["date"])
                if pid in opts:
                    places[pid].setdefault("ideaFor", []).append({"date": day["date"], "text": it["text"], "n": len(opts)})
        r = routes.get(day["date"])
        if day.get("drive"):
            for s in day["drive"]:
                check_ref("place", s, day["date"] + " drive")
            if not r:
                sys.exit(f"{day['date']}: drive listed but no route; run routes.py")
            day["route"] = {
                "km": round(r["km"]),
                "time": fmt_minutes(r["min"] * DRIVE_PAD),
                "legs": [
                    {**leg, "time": fmt_minutes(leg["min"] * DRIVE_PAD)} for leg in r["legs"]
                ],
                "geometry": r["geometry"],
                "maps": gmaps_dir([(places[s]["lat"], places[s]["lon"]) for s in day["drive"]]),
            }

    shown = {ph["src"] for p in places.values() for ph in p["photos"]}
    for f in (trip_dir / "img").glob("*/*.jpg"):
        if f"img/{f.parent.name}/{f.name}" not in shown:
            f.unlink()

    total_km = sum(d["route"]["km"] for d in trip["days"] if "route" in d)
    trip["totals"] = {"km": total_km}
    trip["places"] = list(places.values())
    # Ticket prices are set in advance; everything else (flights, car, meals) is an estimate and shows
    # in italics. A booking can say otherwise with "estimate": true/false.
    for bk in trip.get("bookings", []):
        bk["est"] = bool(bk.get("estimate", bk.get("cat") != "Tickets"))
    (trip_dir / "data.json").write_text(json.dumps(trip, ensure_ascii=False, separators=(",", ":")))
    write_kml(trip, trip_dir / f"{trip['id']}.kml")
    n_opt = sum(1 for p in places.values() if p.get("optional"))
    n_ph = sum(len(p["photos"]) for p in places.values())
    unreviewed = [pid for pid in photos if pid not in review]
    if unreviewed:
        print(f"photos not reviewed yet, so not shown: {', '.join(unreviewed)}")
    print(f"data.json: {len(trip['days'])} days, {len(places) - n_opt} places + {n_opt} optional, {n_ph} photos, {total_km} km of driving")


CAT_ORDER = ["base", "museum", "sight", "food", "transport"]
CAT_NAMES = {"base": "Where we sleep", "museum": "Museums", "sight": "Sights & walks", "food": "Food & drink", "transport": "Airport"}
# Same hues as app/trip.css, as #RRGGBB; KML wants aabbggrr.
CAT_RGB = {"base": "#1E3A8A", "museum": "#7C3AED", "sight": "#0E7490", "food": "#15803D", "transport": "#475569"}
ROUTE_RGB = "#D9480F"
OPTIONAL_RGB = "#8A8F98"


def kml_color(rgb):
    r, g, b = rgb[1:3], rgb[3:5], rgb[5:7]
    return f"ff{b}{g}{r}".lower()


def write_kml(trip, path):
    out = ['<?xml version="1.0" encoding="UTF-8"?>', '<kml xmlns="http://www.opengis.net/kml/2.2"><Document>',
           f"<name>{escape(trip['title'])}</name>"]
    for cat, rgb in CAT_RGB.items():
        out.append(f'<Style id="{cat}"><IconStyle><color>{kml_color(rgb)}</color><scale>1.1</scale></IconStyle></Style>')
    out.append(f'<Style id="optional"><IconStyle><color>{kml_color(OPTIONAL_RGB)}</color><scale>0.8</scale></IconStyle></Style>')
    out.append(f'<Style id="route"><LineStyle><color>{kml_color(ROUTE_RGB)}</color><width>4</width></LineStyle></Style>')
    for cat in CAT_ORDER:
        pts = [p for p in trip["places"] if p.get("cat") == cat and not p.get("optional")]
        if not pts:
            continue
        out.append(f"<Folder><name>{CAT_NAMES[cat]}</name>")
        for p in pts:
            desc = " · ".join(x for x in [p.get("city"), p.get("info"), p.get("url")] if x)
            out.append(
                f"<Placemark><name>{escape(p['name'])}</name><description>{escape(desc)}</description>"
                f"<styleUrl>#{cat}</styleUrl><Point><coordinates>{p['lon']},{p['lat']},0</coordinates></Point></Placemark>"
            )
        out.append("</Folder>")
    opt = [p for p in trip["places"] if p.get("optional")]
    if opt:
        out.append("<Folder><name>Optional, not on the plan</name>")
        for p in sorted(opt, key=lambda p: (CAT_ORDER.index(p["cat"]) if p["cat"] in CAT_ORDER else 9, p["name"])):
            desc = " · ".join(x for x in [CAT_NAMES.get(p["cat"], p["cat"]), p.get("city"), p.get("tip"), p.get("info"), p.get("url")] if x)
            out.append(
                f"<Placemark><name>{escape(p['name'])}</name><description>{escape(desc)}</description>"
                f"<styleUrl>#optional</styleUrl><Point><coordinates>{p['lon']},{p['lat']},0</coordinates></Point></Placemark>"
            )
        out.append("</Folder>")
    out.append("<Folder><name>Driving, day by day</name>")
    for d in trip["days"]:
        if "route" not in d:
            continue
        coords = " ".join(f"{x},{y},0" for x, y in d["route"]["geometry"]["coordinates"])
        out.append(
            f"<Placemark><name>{escape(d['label'] + ': ' + d['title'])}</name>"
            f"<description>{d['route']['time']} · {d['route']['km']} km</description><styleUrl>#route</styleUrl>"
            f"<LineString><tessellate>1</tessellate><coordinates>{coords}</coordinates></LineString></Placemark>"
        )
    out.append("</Folder></Document></kml>")
    path.write_text("\n".join(out))


if __name__ == "__main__":
    main(sys.argv[1])
