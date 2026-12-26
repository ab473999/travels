"""Find photos for each place and save small copies for the map callouts.

Sources, best first:
  1. Wikidata: the place's item, matched by name and checked against its
     coordinates. Its main image, the photos in its Wikipedia article, then
     its Commons category.
  2. Wikimedia Commons file search near the place.
  3. The place's own website (og:image and large photos on the home page).
     Restaurants use this first, since Commons rarely has them.

Per-place overrides in trip.json, under "photos":
  "wikidata": "Q123"       use this item instead of searching
  "search":   "Rocher de la Vierge"   name to search Wikidata/Commons with
  "commons":  ["File:A.jpg"]          add these Commons files first
  "web":      ["https://…/a.jpg"]     add these image URLs first
  "exclude":  ["File:B.jpg", "https://…/logo.jpg"]
  "no_web":   true                    skip the website
  "max":      4                       candidates to keep (default 10, optional places 6)

Every photo is saved as <hash of its source>.jpg. Review them (scripts/contact_sheet.py) and
list the ones to leave out in photos_review.json: {place: {"drop": [id, …]}}. The page shows
the first 6 that remain (4 for optional places).

Reads  trips/<trip>/trip.json + geocache.json
Writes trips/<trip>/photos/<place>/<id>.jpg and photos.json:
       {place: [{"id", "src", "credit", "link", "license", "from"}]}
Places already in photos.json are skipped unless named with --only.

Usage: .venv/bin/python scripts/photos.py trips/<trip> [--only id,id] [--quick] [--shard 1/3]
"""

import fcntl
import hashlib
import html
import io
import json
import math
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from html.parser import HTMLParser
from pathlib import Path

from PIL import Image

# Wikimedia allows 200 requests a minute to clients whose User-Agent carries a contact address,
# 10 without (https://www.mediawiki.org/wiki/Wikimedia_APIs/Rate_limits). Set TRAVELS_CONTACT
# in your shell to use one; it is sent only to Wikimedia.
CONTACT = os.environ.get("TRAVELS_CONTACT", "").strip()
UA = f"travels-trip-planner/1.0 (personal itinerary map; {CONTACT})" if CONTACT else "travels-trip-planner/1.0 (personal itinerary map)"
BROWSER_UA = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36"
COMMONS = "https://commons.wikimedia.org/w/api.php"
WIKIDATA = "https://www.wikidata.org/w/api.php"
WIDTH = 720  # saved width; callouts are 320 px wide, so this is sharp at 2x
SKIP_TITLE = re.compile(
    r"logo|\bmap\b|mapa|plano|\bplan\b|escudo|coat of arms|blason|flag|bandera|drapeau|icon|diagram|locator|location|"
    r"signature|firma|poster|cartel|affiche|svg$|\.gif$|\.png$|\.tif|portrait|retrato|selfie|stamp|sello|ticket|menu|carta|"
    r"MTN|topogr|1:\d|\bcarte\b|karte|metro|estaci[oó]n|station|\bskull|cr[aá]neo|f[oó]sil|fossil|coin|moneda|document|manuscri|"
    r"blas[oó]n|heraldic|armas|wappen|kartel|cartell|programa",
    re.I,
)
SKIP_URL = re.compile(
    r"logo|icon|favicon|sprite|avatar|badge|placeholder|blank|pixel|\.svg|\.gif|tripadvisor|michelin|award|sello|flag|"
    r"stock|shutterstock|istock|adobe|pareja|couple|family|familia|people|persona|model|banner-movil|mapa|map[-_.]",
    re.I,
)


def get(url, ua=UA, raw=False, tries=4, timeout=30):
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": ua, "Accept-Language": "en,es;q=0.8,fr;q=0.6"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                body = r.read()
                if raw:
                    return body, r.headers.get_content_type(), r.geturl()
                data = json.loads(body)
            if isinstance(data, dict) and data.get("error", {}).get("code") in ("cirrussearch-too-busy-error", "maxlag", "ratelimited"):
                time.sleep(3 * (i + 1))
                continue
            return data
        except urllib.error.HTTPError as e:
            if e.code in (429, 503) and i < tries - 1:
                wait = e.headers.get("Retry-After")
                time.sleep(min(int(wait), 60) if wait and wait.isdigit() else 5 * (i + 1))
                continue
            raise urllib.error.HTTPError(url, e.code, f"{e.reason} ({url[:90]})", e.headers, None) from None
        except (urllib.error.URLError, TimeoutError):
            if i < tries - 1:
                time.sleep(2)
                continue
            raise
    return {}


# Stay under Wikimedia's limit (see UA above). Image downloads from upload.wikimedia.org
# are not counted against it.
API_GAP = 0.4 if CONTACT else 6.3
_last_api = [0.0]
QUICK = "--quick" in sys.argv  # skip the Wikidata lookup (about 6 requests) unless a place sets one


def api(base, **params):
    params.update(format="json", formatversion=2)
    wait = _last_api[0] + API_GAP - time.time()
    if wait > 0:
        time.sleep(wait)
    try:
        return get(base + "?" + urllib.parse.urlencode(params))
    finally:
        _last_api[0] = time.time()


def km(a, b):
    (la1, lo1), (la2, lo2) = a, b
    x = math.radians(lo2 - lo1) * math.cos(math.radians((la1 + la2) / 2))
    y = math.radians(la2 - la1)
    return 6371 * math.hypot(x, y)


# ---------- Wikidata + Wikipedia ----------

def wikidata_item(name, at, radius_km, langs, qid=None):
    """The item for this place, matched by name and checked to lie within radius_km. Returns (qid, entity)."""
    if qid:
        e = api(WIKIDATA, action="wbgetentities", ids=qid, props="claims|sitelinks").get("entities", {}).get(qid)
        return (qid, e) if e else (None, None)
    for lang in langs[:2]:  # second language only if the first finds nothing nearby
        hits = api(WIKIDATA, action="wbsearchentities", search=name, language=lang, uselang=lang, limit=8, type="item").get("search", [])
        if not hits:
            continue
        ents = api(WIKIDATA, action="wbgetentities", ids="|".join(h["id"] for h in hits), props="claims|sitelinks").get("entities", {})
        best = None
        for h in hits:
            e = ents.get(h["id"]) or {}
            coord = e.get("claims", {}).get("P625")
            v = coord and coord[0]["mainsnak"].get("datavalue", {}).get("value")
            if not v:
                continue
            d = km(at, (v["latitude"], v["longitude"]))
            if d <= radius_km and (best is None or d < best[1]):
                best = (h["id"], d, e)
        if best:
            return best[0], best[2]
    return None, None


def item_titles(qid, e, langs, city=False):
    """Candidate Commons files for an item, best first. Each source costs one request, made only when reached.
    For a city the Wikipedia article's photos come first: they show what the city is known for."""
    claims, links = e.get("claims", {}), e.get("sitelinks", {})
    for prop in ("P18", "P8592", "P5775"):  # image, aerial view, interior
        for c in claims.get(prop, []):
            v = c["mainsnak"].get("datavalue", {}).get("value")
            if v:
                yield "File:" + v

    def article():
        for lang in langs:
            if f"{lang}wiki" in links:
                r = api(f"https://{lang}.wikipedia.org/w/api.php", action="parse", page=links[f"{lang}wiki"]["title"], prop="images", redirects=1)
                yield from ("File:" + img.replace("_", " ") for img in r.get("parse", {}).get("images", []))
                return

    def tagged():  # files tagged on Commons as showing this place: usually the most on-topic
        r = api(COMMONS, action="query", list="search", srnamespace=6, srlimit=15, srsearch=f"haswbstatement:P180={qid} filetype:bitmap")
        yield from (h["title"] for h in r.get("query", {}).get("search", []))

    if city:
        yield from article()
        yield from tagged()
    else:
        yield from tagged()
        yield from article()
    cat = claims.get("P373")
    name = cat and cat[0]["mainsnak"].get("datavalue", {}).get("value")
    if name:
        r = api(COMMONS, action="query", list="categorymembers", cmtitle="Category:" + name, cmtype="file", cmlimit=30)
        yield from (m["title"] for m in r.get("query", {}).get("categorymembers", []))


def commons_search(name, at, radius_m):
    q = f"{name} filetype:bitmap nearcoord:{radius_m}m,{at[0]:.5f},{at[1]:.5f}"
    r = api(COMMONS, action="query", list="search", srnamespace=6, srlimit=12, srsearch=q)
    yield from (h["title"] for h in r.get("query", {}).get("search", []))


def commons_info(titles):
    out = {}
    for i in range(0, len(titles), 40):
        r = api(COMMONS, action="query", titles="|".join(titles[i:i + 40]), prop="imageinfo",
                iiprop="url|size|mime|extmetadata", iiurlwidth=960, iiextmetadatafilter="Artist|LicenseShortName")
        for pg in r.get("query", {}).get("pages", []):
            ii = (pg.get("imageinfo") or [None])[0]
            if ii:
                out[pg["title"]] = ii
    return out


def strip_tags(s):
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", s or ""))).strip()


# ---------- websites ----------

class ImgParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.meta, self.imgs = [], []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "meta" and (a.get("property") or a.get("name") or "").lower() in ("og:image", "og:image:url", "twitter:image"):
            if a.get("content"):
                self.meta.append(a["content"])
        elif tag in ("img", "source"):
            srcset = a.get("srcset") or a.get("data-srcset")
            if srcset:
                parts = [p.strip().split(" ")[0] for p in srcset.split(",") if p.strip()]
                if parts:
                    self.imgs.append(parts[-1])  # largest is usually last
            for k in ("data-src", "data-lazy-src", "src"):
                if a.get(k) and not a[k].startswith("data:"):
                    self.imgs.append(a[k])
                    break


def website_images(url):
    try:
        body, ctype, final = get(url, ua=BROWSER_UA, raw=True, tries=2, timeout=20)
    except Exception as e:  # noqa: BLE001 - a dead site just means no web photos
        print(f"    web: {e}")
        return []
    if "html" not in ctype:
        return []
    p = ImgParser()
    try:
        p.feed(body.decode("utf-8", "replace"))
    except Exception:  # noqa: BLE001
        pass
    urls = [urllib.parse.urljoin(final, html.unescape(u)) for u in p.meta + p.imgs]
    urls += [urllib.parse.urljoin(final, m) for m in re.findall(r"url\(['\"]?([^'\")]+\.(?:jpe?g|webp))", body.decode("utf-8", "replace"), re.I)]
    return [u for u in dict.fromkeys(urls) if u.startswith("http") and not SKIP_URL.search(u)]


# ---------- images ----------

def ahash(img):
    g = img.convert("L").resize((8, 8))
    px = list(g.tobytes())
    avg = sum(px) / 64
    return sum(1 << i for i, v in enumerate(px) if v > avg)


def looks_like_graphic(img):
    """Cutouts, drawings, logos and text panels, as opposed to photos."""
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        alpha = img.convert("RGBA").getchannel("A").resize((64, 64))
        if sum(1 for a in alpha.tobytes() if a < 250) > 40:  # transparent areas: a cutout
            return True
    small = img.convert("RGB").resize((64, 64))
    px = list(zip(*[iter(small.tobytes())] * 3))
    flat = sum(1 for r, g, b in px if max(r, g, b) < 14 or min(r, g, b) > 242)
    if flat > 0.28 * len(px):  # big pure black or white areas
        return True
    if len(set((r >> 3, g >> 3, b >> 3) for r, g, b in px)) < 220:  # few colours: an illustration
        return True
    return False


def save_image(data, folder, key, hashes, min_w=600, min_ratio=0.75, max_ratio=2.4):
    """Save a usable photo as <folder>/<hash of its source>.jpg; return the file name, or None."""
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:  # noqa: BLE001
        return None
    w, h = img.size
    if w < min_w or h < 300 or not (min_ratio <= w / h <= max_ratio) or looks_like_graphic(img):
        return None
    hsh = ahash(img)
    if any(bin(hsh ^ o).count("1") <= 10 for o in hashes):
        return None
    hashes.append(hsh)
    img = img.convert("RGB")
    if w > WIDTH:
        img = img.resize((WIDTH, round(h * WIDTH / w)), Image.LANCZOS)
    name = photo_id(key) + ".jpg"
    folder.mkdir(parents=True, exist_ok=True)
    img.save(folder / name, "JPEG", quality=80, optimize=True, progressive=True)
    return name


def photo_id(source):
    """Stable id for a photo, from where it came from, so review decisions survive re-fetching."""
    return hashlib.sha1(source.encode()).hexdigest()[:10]


def photos_for(p, at, folder, limit):
    o = p.get("photos", {})
    excl = set(o.get("exclude", []))
    french = p.get("city", "") in ("Saint-Jean-de-Luz", "Bayonne", "Biarritz", "Ciboure", "Anglet", "Guéthary", "Espelette", "Hendaye", "Bidart", "Sare", "Ainhoa")
    langs = ["en", "fr", "es", "eu"] if french else ["en", "es", "eu", "fr"]
    is_venue = p["cat"] == "food"
    name = o.get("search") or p["name"]

    # Restaurants rarely have their own Wikidata item, and a name search finds
    # namesakes (Elkano the restaurant vs. the explorer's statue), so they need an explicit id or search.
    def titles():
        yield from o.get("commons", [])
        # Optional extras get the cheaper search only (two requests instead of about seven).
        if o.get("wikidata") or o.get("search") or not (is_venue or p.get("optional") or QUICK):
            qid, e = wikidata_item(name, at, 3, langs, o.get("wikidata"))
            found["qid"] = qid
            if qid:
                yield from item_titles(qid, e, langs, city=p["cat"] == "base")
        yield from commons_search(name, at, 250 if is_venue else 1500)

    found = {}
    web = list(o.get("web", []))
    site = o.get("site") or p.get("url")
    if site and not o.get("no_web"):
        web += website_images(site)
        root = "{0.scheme}://{0.netloc}/".format(urllib.parse.urlparse(site))
        if root.rstrip("/") != site.rstrip("/"):
            web += website_images(root)
    web = [u for u in dict.fromkeys(web) if u not in excl]

    got, hashes = [], []
    stream, seen = titles(), set()

    def next_batch(n=12):
        batch = []
        for t in stream:
            if t in seen or t in excl or SKIP_TITLE.search(t):
                continue
            seen.add(t)
            batch.append(t)
            if len(batch) >= n:
                break
        return batch

    def from_commons(budget):
        while len(got) < budget:
            batch = next_batch()
            if not batch:
                return
            info = commons_info(batch)
            for t in batch:
                if len(got) >= budget:
                    break
                ii = info.get(t)
                if not ii or ii.get("mime") != "image/jpeg" or "thumburl" not in ii:
                    continue
                try:
                    data, _, _ = get(ii["thumburl"], raw=True)
                except Exception:  # noqa: BLE001
                    continue
                time.sleep(0.3)
                fname = save_image(data, folder, t, hashes)
                if fname:
                    meta = ii.get("extmetadata", {})
                    artist = strip_tags(meta.get("Artist", {}).get("value", "")) or "Unknown"
                    lic = strip_tags(meta.get("LicenseShortName", {}).get("value", ""))
                    got.append({"id": fname[:-4], "src": fname, "credit": f"{artist[:60]} / Wikimedia Commons", "license": lic,
                                "link": ii.get("descriptionurl", ""), "from": t})

    web_q = list(web)
    tried = [0]

    def from_web(budget):
        while web_q and len(got) < budget and tried[0] < 24:
            u = web_q.pop(0)
            tried[0] += 1
            try:
                data, ctype, _ = get(u, ua=BROWSER_UA, raw=True, tries=1, timeout=20)
            except Exception:  # noqa: BLE001
                continue
            if not ctype.startswith("image/"):
                continue
            fname = save_image(data, folder, u, hashes)
            if fname:
                link = site or u
                host = urllib.parse.urlparse(link).netloc.removeprefix("www.")
                got.append({"id": fname[:-4], "src": fname, "credit": host, "license": "", "link": link, "from": u})

    if p["cat"] == "food":  # a restaurant's own photos show the food and the room
        from_web(min(limit, 6))
        if len(got) < 4:
            from_commons(limit)
        from_web(limit)
    else:
        from_commons(limit)
        from_web(limit)
    return found.get("qid"), got


def main():
    trip_dir = Path(sys.argv[1])
    only = None
    if "--only" in sys.argv:
        only = set(sys.argv[sys.argv.index("--only") + 1].split(","))
    trip = json.loads((trip_dir / "trip.json").read_text())
    cache = json.loads((trip_dir / "geocache.json").read_text())
    out_path = trip_dir / "photos.json"
    out = json.loads(out_path.read_text()) if out_path.exists() else {}
    shard = None  # --shard 1/3: this worker takes every third place (Wikimedia allows 3 at once)
    if "--shard" in sys.argv:
        k, n = map(int, sys.argv[sys.argv.index("--shard") + 1].split("/"))
        shard = (k - 1, n)
    for i, p in enumerate(trip["places"]):
        if shard and i % shard[1] != shard[0]:
            continue
        if only is not None and p["id"] not in only:
            continue
        if only is None and p["id"] in out:
            continue
        if "lat" in p:
            at = (p["lat"], p["lon"])
        else:
            hit = cache.get(p.get("q") or p["name"])
            if not hit:
                print(f"  {p['id']}: no coordinates, skipped")
                continue
            at = (hit["lat"], hit["lon"])
        folder = trip_dir / "photos" / p["id"]
        for old in folder.glob("*.jpg"):
            old.unlink()
        # Candidates, more than the page shows, so bad ones can be dropped in photos_review.json.
        limit = p.get("photos", {}).get("max") or (6 if p.get("optional") else 14 if p["cat"] == "base" else 10)
        try:
            qid, got = photos_for(p, at, folder, limit)
        except Exception as e:  # noqa: BLE001
            print(f"  {p['id']}: failed ({e})")
            continue
        for g in got:
            g["src"] = f"photos/{p['id']}/{g['src']}"
        print(f"  {p['id']}: {len(got)} photos" + (f" (wikidata {qid})" if qid else ""))
        # Re-read before writing, under a lock, so other workers' results are kept.
        with open(trip_dir / ".photos.lock", "w") as lock:
            fcntl.flock(lock, fcntl.LOCK_EX)
            out = json.loads(out_path.read_text()) if out_path.exists() else {}
            out[p["id"]] = got
            out_path.write_text(json.dumps(out, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
