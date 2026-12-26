# Travels

Trip plans: a map page for each trip (Map / Plan / Bookings), plus an itinerary spreadsheet.

Trips so far:

- `trips/2027-02-basque-country`: Santander, Bilbao, San Sebastián and the French Basque coast,
  late February 2027, by car from Bilbao airport.

## Run it locally

Everything the page needs is in the repo (data, routes, photos), so there is nothing to install or
build. You only need Python 3, which macOS already has.

1. Get the files: on GitHub, **Code › Download ZIP** and unzip it, or `git clone` the repo.
2. Open a terminal in the folder (in Cursor: **File › Open Folder**, then **Terminal › New Terminal**).
3. Start a local web server:

       python3 -m http.server 4180

4. Open http://localhost:4180/trips/2027-02-basque-country/

Use `localhost` exactly as written: the map tiles are free on localhost, and opening `index.html`
directly from disk does not work because the page loads its data over HTTP. Stop the server with
Ctrl+C. On macOS, `./serve basque` does steps 3 and 4 in one go.

## Layout

```
trips/<trip>/trip.json     the plan: places, stays, days (timed items), bookings, budget inputs, notes
trips/<trip>/index.html    map page (Map / Plan / Bookings); loads data.json
trips/<trip>/img/          photos shown on the map (from Wikimedia Commons, credited in each photo)
app/trip.js, app/trip.css  shared page code (Leaflet, Stadia tiles, Lucide icons, Big Shoulders + Barlow, light/dark)
scripts/geocode.py         place names to coordinates (OpenStreetMap Nominatim, cached in geocache.json)
scripts/routes.py          driving routes per day (OSRM) to routes.json
scripts/photos.py          candidate photos per place (Wikimedia Commons, restaurants' own sites)
scripts/build.py           data.json for the page + a .kml for Google My Maps
scripts/sheet.py           the .xlsx itinerary
```

The Itinerary tab of the spreadsheet has one block per week, Sunday to Saturday, days as columns
(Description / Cost / Confirmation), hour slots for activities. Cost and confirmation cells point at
the Bookings tab.

## Change a trip

Edit `trips/<trip>/trip.json`, then `./build trips/<trip>`. That creates a Python environment in
`.venv` on first run and regenerates the map data, KML and xlsx.

Hotels are not chosen: each stay names a city and the areas to look in, and has no price until you pick the hotel.

To link your own copy of the spreadsheet or a shared folder from the page header, add
`trips/<trip>/local.json` (not committed):

```json
{ "sheetUrl": "https://…", "driveFolderUrl": "https://…" }
```

## Photos on the map

`scripts/photos.py` (run by `./build`) fetches candidate photos for each place from Wikimedia
Commons and, for restaurants, their own websites. Candidates go to `trips/<trip>/photos/` (not
committed). Nothing shows on the map until it is reviewed:

    .venv/bin/python scripts/contact_sheet.py trips/<trip> /tmp/sheet.jpg      # numbered thumbnails
    .venv/bin/python scripts/review_photos.py trips/<trip> castro=+3,2,6 faro=ok bio=-2

`+3,2,6` shows those photos in that order, `-2` leaves one out, `ok` keeps all, `none` shows none.
Decisions live in `photos_review.json`. The build copies the shown Commons photos into `img/`;
restaurant photos load from the restaurants' own sites.

Wikimedia allows 10 requests a minute without a contact address and 200 with one. To go fast, put
an address in your shell profile; it is sent only to Wikimedia:

    export TRAVELS_CONTACT="you@example.com"     # in ~/.zshenv
