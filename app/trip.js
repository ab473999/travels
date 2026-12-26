/* Travels: trip page. Reads ./data.json (built by scripts/build.py). */
(() => {
  const $ = (s, el = document) => el.querySelector(s);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const icon = (name, cls = "") => `<i data-lucide="${name}" class="${cls}"></i>`;

  const PIN_ICON = { museum: "landmark", sight: "camera", food: "utensils", base: "bed-double", transport: "plane" };
  const KIND_ICON = { museum: "landmark", sight: "footprints", food: "utensils", drive: "car", travel: "plane", hotel: "bed-double", relax: "coffee" };
  const CAT_LABEL = { base: "Where we sleep", museum: "Museums", sight: "Sights & walks", food: "Food & drink", transport: "Airport" };
  // Stadia Maps serves these without an API key on localhost. If they fail, fall back to OSM.
  const TILES = {
    light: "https://tiles.stadiamaps.com/tiles/alidade_smooth/{z}/{x}/{y}{r}.png",
    dark: "https://tiles.stadiamaps.com/tiles/alidade_smooth_dark/{z}/{x}/{y}{r}.png",
  };
  const OSM_TILES = "https://tile.openstreetmap.org/{z}/{x}/{y}.png";
  let tileErrors = 0;

  let data, map, tiles;
  let selected = null;
  const places = {}, bookings = {}, markers = {}, routes = {};
  const hidden = new Set();
  let showOptional = true;
  // Photos off: no photo cards on the map and no pictures in hover cards or popups, just the route and the pins.
  let showPhotos = true;

  /* ---------- helpers ---------- */
  const stayFor = (date) =>
    data.stays.find((s) => {
      const start = new Date(s.checkin + "T12:00:00");
      const d = new Date(date + "T12:00:00");
      return d >= start && (d - start) / 864e5 < s.nights;
    });
  const money = (n, cur) =>
    n == null || n === "" ? "" : new Intl.NumberFormat("en-US", { style: "currency", currency: cur || "EUR", maximumFractionDigits: 0 }).format(n);
  // A booking's price: italic when it's an estimate, upright when it's a set price (tickets).
  const price = (b) => {
    const m = money(b.cost, b.cur);
    return m && b.est ? `<i class="est">${m}</i>` : m;
  };

  // Same rule as scripts/sheet.py: a guessed price in free text ("about €25/night", "under €2") is italic,
  // like the estimated costs; set prices ("€14", "Menu €44") stay upright.
  const EST_RE = /\b(?:about|around|roughly|under)\s+[€$]\s?\d[\d.,]*(?:\s?[–-]\s?[€$]?\d[\d.,]*)?(?:\s?(?:pp|per person|\/night|a night|\/kg|each way|one way|a day|\/day))?/gi;
  const estText = (s) => esc(s).replace(EST_RE, (m) => `<i class="est">${m}</i>`);

  function tagFor(b) {
    if (!b) return "";
    if (b.status === "Booked") return `<span class="tag booked">${esc(b.conf || "Booked")}</span>`;
    if (b.status === "To book") return `<span class="tag book">Book</span>`;
    return "";
  }

  function placeLink(id, text) {
    const p = places[id];
    if (!p) return esc(text);
    return `<a class="place" href="#" data-place="${esc(id)}">${esc(text)}</a>`;
  }

  // A plan item's text. A meal with "options" lists its suggestions under it: pick one later.
  function itemHtml(it) {
    const main = it.place ? placeLink(it.place, it.text) : esc(it.text);
    if (!it.options?.length) return main;
    const opts = it.options.map((id) => placeLink(id, places[id]?.short || places[id]?.name || id)).join('<span class="or"> or </span>');
    return `${main}<span class="opts">${opts}</span>`;
  }

  /* ---------- header ---------- */
  function renderHeader() {
    document.title = `${data.title} · Travels`;
    $("#title").textContent = data.title;
    const nights = data.stays.reduce((n, s) => n + s.nights, 0);
    $("#sub").textContent = `${data.dates} · ${data.travelers} travelers · ${nights} nights · about ${data.totals.km.toLocaleString()} km of driving`;
    // The Sheet button opens your own copy if local.json links one, otherwise downloads the xlsx.
    const sheet = $("#sheet");
    if (data.sheetUrl) {
      sheet.href = data.sheetUrl;
      sheet.title = "Open the itinerary sheet";
    } else {
      sheet.href = `${data.id}.xlsx`;
      sheet.setAttribute("download", `${data.id}.xlsx`);
      sheet.removeAttribute("target");
      sheet.title = "Download the itinerary spreadsheet (.xlsx)";
    }
    $("#kml").href = `${data.id}.kml`;
    $("#kml").setAttribute("download", `${data.id}.kml`);
  }

  /* ---------- weeks (Sunday to Saturday, like the trip sheets) ---------- */
  const pad = (n) => String(n).padStart(2, "0");
  const isoOf = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const dateOf = (s) => new Date(s + "T12:00:00");
  const fmtShort = (s) => dateOf(s).toLocaleDateString("en-US", { month: "short", day: "numeric" });

  function weeksOf(days) {
    const start = dateOf(days[0].date);
    start.setDate(start.getDate() - start.getDay());
    const last = dateOf(days[days.length - 1].date);
    const out = [];
    while (start <= last) {
      const w = [];
      for (let i = 0; i < 7; i++) {
        const d = new Date(start);
        d.setDate(start.getDate() + i);
        w.push(isoOf(d));
      }
      out.push(w);
      start.setDate(start.getDate() + 7);
    }
    return out;
  }
  let weeks = [];
  let shownWeek = 0;
  const dayBy = {};

  function costConf(bid) {
    const b = bookings[bid];
    if (!b) return "";
    const conf = b.conf ? esc(b.conf) : b.status === "Walk-in" ? "" : esc((b.status || "").toUpperCase());
    const cls = b.status === "Booked" ? "cc booked" : b.status === "To book" ? "cc tobook" : "cc";
    const parts = [price(b), conf].filter(Boolean);
    return parts.length ? `<span class="${cls}">${parts.join(" · ")}</span>` : "";
  }

  /* ---------- map view: week strip, days as columns ---------- */
  function renderStrip() {
    $("#weeks").innerHTML = weeks
      .map((w, i) => `<button data-week="${i}" aria-selected="${i === shownWeek}">Week ${i + 1}<span>${fmtShort(w[0])} – ${fmtShort(w[6])}</span></button>`)
      .join("");
    $("#stays").innerHTML = data.stays
      .map((s) => `<span class="stay"><b>${esc(s.city)}</b> ${s.nights}n</span>`)
      .join('<span class="arrow">→</span>');
    $("#strip").innerHTML = weeks[shownWeek]
      .map((ds) => {
        const d = dayBy[ds];
        const dt = dateOf(ds);
        const dow = dt.toLocaleDateString("en-US", { weekday: "short" });
        if (!d) return `<div class="sday off"><div class="sday-head"><span class="dow">${dow}</span><span class="dom">${dt.getDate()}</span></div></div>`;
        const items = (d.items || [])
          .map((it) => {
            return `<li class="k-${esc(it.kind)}"><time>${esc(it.t || "")}</time><span>${itemHtml(it)}${tagFor(bookings[it.booking])}</span></li>`;
          })
          .join("");
        return `<div class="sday${ds === selected ? " sel" : ""}" data-date="${ds}">
          <button class="sday-head" title="Show this day on the map"><span class="dow">${dow}</span><span class="dom">${dt.getDate()}</span>
            <span class="sday-title">${esc(d.title)}</span></button>
          <div class="sday-meta">${dayMeta(d)}</div>
          <ol class="sday-items">${items}</ol>
          ${d.route ? `<a class="gmaps" href="${esc(d.route.maps)}" target="_blank" rel="noopener">${icon("navigation")}Drive in Google Maps</a>` : ""}
        </div>`;
      })
      .join("");
    lucide.createIcons();
  }

  function wireStrip() {
    $("#weeks").addEventListener("click", (e) => {
      const b = e.target.closest("button[data-week]");
      if (!b) return;
      shownWeek = Number(b.dataset.week);
      renderStrip();
    });
    $("#strip").addEventListener("click", (e) => {
      const a = e.target.closest("a.place");
      if (a) {
        e.preventDefault();
        focusPlace(a.dataset.place);
        return;
      }
      const head = e.target.closest(".sday-head");
      const col = head && head.closest(".sday[data-date]");
      if (!col) return;
      selectDay(col.dataset.date === selected ? null : col.dataset.date);
    });
    $("#overview").addEventListener("click", () => selectDay(null));
    // Fold the days away for a bigger map; the choice is remembered on this browser.
    const fold = (on) => {
      $(".strip").classList.toggle("folded", on);
      $("#fold").setAttribute("aria-expanded", String(!on));
      $("#fold span").textContent = on ? "Show days" : "Hide days";
      $("#fold").title = on ? "Show the days again" : "Hide the days to make the map bigger";
      try { localStorage.setItem("travels.stripFolded", on ? "1" : ""); } catch {}
      map?.invalidateSize();
    };
    $("#fold").addEventListener("click", () => fold(!$(".strip").classList.contains("folded")));
    let folded = false;
    try { folded = localStorage.getItem("travels.stripFolded") === "1"; } catch {}
    if (folded) fold(true);
  }

  function dayMeta(d) {
    const out = [];
    if (d.flight) out.push(`<span>${icon("plane")}${esc(d.flight)}</span>`);
    if (d.route) out.push(`<span>${icon("car")}${d.route.time} · ${d.route.km} km</span>`);
    const s = stayFor(d.date);
    if (s) out.push(`<span>${icon("bed-double")}${esc(s.city)}</span>`);
    return out.join("");
  }

  // The map style comes from the CSS variable --tiles (a Stadia style name), so a style sheet
  // in app/styles/ can change it for light and dark. Falls back to OpenStreetMap after tile errors.
  function tileUrl() {
    if (TILES.light === OSM_TILES) return OSM_TILES;
    const name = getComputedStyle(document.documentElement).getPropertyValue("--tiles").trim() || "alidade_smooth";
    const ext = name === "stamen_watercolor" ? ".jpg" : "{r}.png";
    return `https://tiles.stadiamaps.com/tiles/${name}/{z}/{x}/{y}${ext}`;
  }

  /* ---------- map ---------- */
  function initMap() {
    map = L.map("map", { zoomControl: true, attributionControl: true });
    tiles = L.tileLayer(tileUrl(), {
      maxZoom: 19,
      attribution:
        '&copy; <a href="https://stadiamaps.com/">Stadia Maps</a> &copy; <a href="https://openmaptiles.org/">OpenMapTiles</a> &copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a>',
    }).addTo(map);
    tiles.on("tileerror", () => {
      if (++tileErrors === 4) {
        TILES.light = TILES.dark = OSM_TILES;
        tiles.setUrl(OSM_TILES);
        document.documentElement.classList.add("osm-tiles");
      }
    });

    for (const d of data.days) {
      if (!d.route) continue;
      routes[d.date] = L.geoJSON(d.route.geometry, { style: routeStyle(false, false) })
        .bindTooltip(`${d.label}: ${d.route.time} · ${d.route.km} km`, { sticky: true })
        .on("click", () => openDay(d.date))
        .addTo(map);
    }

    for (const p of data.places) {
      const opt = !!p.optional, base = p.cat === "base";
      const size = base ? 34 : opt ? 22 : 28;
      const m = L.marker([p.lat, p.lon], {
        icon: L.divIcon({
          className: "",
          html: `<span class="pin ${p.cat}${opt ? " opt" : ""}">${icon(PIN_ICON[p.cat] || "map-pin")}</span>`,
          iconSize: [size, size],
          iconAnchor: [size / 2, size / 2],
        }),
        zIndexOffset: base ? 1000 : opt ? -1000 : 0,
        riseOnHover: true,
      })
        // Hover shows a small card; click opens the full callout with the photos.
        .bindTooltip(() => tipHtml(p), { direction: "top", offset: [0, -size / 2 - 2], className: `tipcard-wrap c-${opt ? "opt" : p.cat}`, opacity: 1 })
        .bindPopup(() => popupHtml(p), { maxWidth: 320, minWidth: p.photos?.length ? 320 : 240, className: "pop-wrap", autoPanPadding: [24, 24] })
        .on("popupopen", () => m.closeTooltip())
        // No hover card when the place's card is already on the map.
        .on("tooltipopen", () => (m.isPopupOpen() || cardsShown.has(p.id)) && m.closeTooltip());
      if (visible(p)) m.addTo(map);
      markers[p.id] = m;
    }
    initCards();
    map.on("popupopen", (e) => {
      lucide.createIcons();
      wireCarousel(e.popup.getElement());
    });
    document.addEventListener("keydown", (e) => {
      if (e.target.closest?.("input, textarea") || !["ArrowLeft", "ArrowRight"].includes(e.key)) return;
      const car = document.querySelector(".leaflet-popup .car");
      if (car?.go) {
        car.go(e.key === "ArrowLeft" ? -1 : 1);
        e.preventDefault();
      }
    });
    fitAll();
    renderLegend();
  }

  /* ---------- photo cards that stay on the map ----------
     Tiers: 0 the towns where we sleep, 1 key stops (museums and sights with 2 h or more on the plan),
     2 other planned stops, 3 optional extras. Each tier shows cards from a zoom level up;
     a card that would overlap a more important one waits for more zoom. The rest show the
     same card on hover. */
  const CARD_MINZOOM = [0, 9, 13, Infinity];
  const CARD_W = 156, CARD_PHOTO = 88, CARD_TEXT = 42, CARD_ARROW = 7;
  const cards = {}, cardsShown = new Set();
  let placeInfo = {};

  const toMin = (t) => {
    const [h, m] = t.split(":").map(Number);
    return (h || 24) * 60 + (m || 0);
  };

  function planStats() {
    const info = {};
    for (const d of data.days) {
      const its = (d.items || []).filter((it) => it.t);
      its.forEach((it, i) => {
        const start = toMin(it.t);
        const end = it.end ? toMin(it.end) : i + 1 < its.length ? toMin(its[i + 1].t) : start + 90;
        for (const id of [it.place, ...(it.options || [])].filter(Boolean)) {
          const x = (info[id] ||= { mins: 0, first: null });
          x.mins += Math.max(0, Math.min(end - start, 240));
          x.first ||= { day: d, t: it.t };
        }
      });
    }
    return info;
  }

  function tierOf(p) {
    if (p.optional) return 3;
    if (p.cat === "base") return 0;
    if ((p.cat === "museum" || p.cat === "sight") && (placeInfo[p.id]?.mins || 0) >= 120) return 1;
    return 2;
  }

  function cardMeta(p) {
    if (p.cat === "base") {
      const st = data.stays.find((s) => s.base === p.id);
      if (st) return `${st.nights} nights from ${dayBy[st.checkin]?.label || st.checkin}`;
    }
    const f = placeInfo[p.id]?.first;
    return f ? `${f.day.label} · ${f.t}` : p.city || "";
  }

  function cardHtml(p, pos) {
    const ph = p.photos?.[0];
    return `<div class="mcard pos-${pos} c-${p.optional ? "opt" : p.cat}" style="width:${CARD_W}px">
      ${ph ? `<img src="${esc(ph.src)}" alt="" style="height:${CARD_PHOTO}px">` : ""}
      <div class="mc-body" style="height:${CARD_TEXT}px"><b>${esc(p.name)}</b><span>${esc(cardMeta(p))}</span></div></div>`;
  }

  // Where a card can sit around its pin, in order of preference. Box offsets are relative to the pin centre.
  const CARD_POS = ["above", "below", "right", "left"];
  function cardGeom(pos, h, r) {
    const W = CARD_W, A = CARD_ARROW, g = r + 2, body = h - A;
    if (pos === "above") return { size: [W, h], anchor: [W / 2, h + g], box: [-W / 2, -g - h, W / 2, -g] };
    if (pos === "below") return { size: [W, h], anchor: [W / 2, -g], box: [-W / 2, g, W / 2, g + h] };
    if (pos === "right") return { size: [W + A, body], anchor: [-g, body / 2], box: [g, -body / 2, g + W + A, body / 2] };
    return { size: [W + A, body], anchor: [W + A + g, body / 2], box: [-g - W - A, -body / 2, -g, body / 2] };
  }

  function initCards() {
    placeInfo = planStats();
    for (const p of data.places) {
      p.tier = tierOf(p);
      if (p.tier === 3) continue;
      const pinR = p.cat === "base" ? 17 : 14;
      const h = (p.photos?.length ? CARD_PHOTO : 0) + CARD_TEXT + CARD_ARROW;
      const icons = {};
      for (const pos of CARD_POS) {
        const g = cardGeom(pos, h, pinR);
        icons[pos] = L.divIcon({ className: "mcard-wrap", html: cardHtml(p, pos), iconSize: g.size, iconAnchor: g.anchor });
      }
      cards[p.id] = {
        h,
        pinR,
        icons,
        pos: "above",
        m: L.marker([p.lat, p.lon], { icon: icons.above, zIndexOffset: 3000 - p.tier * 200, keyboard: false }).on("click", () =>
          markers[p.id].openPopup()
        ),
      };
    }
    let raf = 0;
    const relayout = () => {
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(layoutCards);
    };
    map.on("zoomend moveend resize", relayout);
  }

  function layoutCards() {
    const z = map.getZoom();
    const size = map.getSize();
    const dayIds = selected ? dayPlaceIds(dayBy[selected]) : null;
    const pt = (p) => map.latLngToContainerPoint([p.lat, p.lon]);
    const want = data.places
      .filter((p) => showPhotos && cards[p.id] && visible(p) && z >= CARD_MINZOOM[p.tier] && (!dayIds || dayIds.has(p.id)))
      .sort((a, b) => a.tier - b.tier || (placeInfo[b.id]?.mins || 0) - (placeInfo[a.id]?.mins || 0));
    // Cards may not cover each other, nor the pins of the places that are in play.
    // A card may cover the pins of less important places, not of equal or more important ones.
    const pins = want.map((p) => {
      const c = pt(p), r = cards[p.id].pinR;
      return { id: p.id, tier: p.tier, x1: c.x - r, x2: c.x + r, y1: c.y - r, y2: c.y + r };
    });
    const hit = (a, b) => a.x1 < b.x2 && a.x2 > b.x1 && a.y1 < b.y2 && a.y2 > b.y1;
    // The legend and the zoom buttons count as taken.
    const mapRect = map.getContainer().getBoundingClientRect();
    const boxes = [$("#legend"), $(".leaflet-control-zoom")].filter(Boolean).map((el) => {
      const r = el.getBoundingClientRect();
      return { x1: r.left - mapRect.left, x2: r.right - mapRect.left, y1: r.top - mapRect.top, y2: r.bottom - mapRect.top };
    });
    const inside = (b) => b.x1 >= 0 && b.y1 >= 0 && b.x2 <= size.x && b.y2 <= size.y - 18; // 18: attribution line
    const show = new Map();
    for (const p of want) {
      const c = cards[p.id], at = pt(p);
      if (at.x < -60 || at.x > size.x + 60 || at.y < -60 || at.y > size.y + 60) continue;
      for (const pos of CARD_POS) {
        const [x1, y1, x2, y2] = cardGeom(pos, c.h, c.pinR).box;
        const box = { x1: at.x + x1 - 3, y1: at.y + y1 - 3, x2: at.x + x2 + 3, y2: at.y + y2 + 3 };
        if (!inside(box) || boxes.some((b) => hit(box, b)) || pins.some((q) => q.id !== p.id && q.tier <= p.tier && hit(box, q))) continue;
        boxes.push(box);
        show.set(p.id, pos);
        break;
      }
    }
    for (const [id, c] of Object.entries(cards)) {
      const pos = show.get(id);
      if (pos && pos !== c.pos) {
        c.m.setIcon(c.icons[pos]);
        c.pos = pos;
      }
      if (pos && !c.m._map) c.m.addTo(map);
      else if (!pos && c.m._map) c.m.remove();
    }
    cardsShown.clear();
    show.forEach((_, id) => cardsShown.add(id));
  }

  function routeStyle(sel, dim) {
    const c = getComputedStyle(document.documentElement).getPropertyValue("--accent").trim() || "#d9480f";
    return { color: c, weight: sel ? 6 : 4, opacity: dim ? 0.22 : 0.9, lineCap: "round", lineJoin: "round" };
  }

  const visible = (p) => !hidden.has(p.cat) && (!p.optional || showOptional);
  const credit = (ph) => (ph.license ? `${ph.credit} · ${ph.license}` : ph.credit);

  function daysOf(p) {
    return p.days
      .map((ds) => dayBy[ds])
      .filter(Boolean)
      .map((d) => d.label)
      .join(", ");
  }

  function carouselHtml(p) {
    const ph = p.photos || [];
    if (!ph.length) return "";
    const slides = ph
      .map((f, i) => `<figure data-credit="${esc(credit(f))}" data-link="${esc(f.link)}"><img src="${esc(f.src)}" alt="${esc(p.name)}, photo ${i + 1}"${i > 1 ? ' loading="lazy"' : ""} draggable="false"></figure>`)
      .join("");
    const nav =
      ph.length > 1
        ? `<button class="car-btn prev" aria-label="Previous photo">${icon("chevron-left")}</button>
           <button class="car-btn next" aria-label="Next photo">${icon("chevron-right")}</button>
           <span class="car-count">1 / ${ph.length}</span>`
        : "";
    return `<div class="car"><div class="car-track">${slides}</div>${nav}
      <a class="car-credit" href="${esc(ph[0].link)}" target="_blank" rel="noopener">${esc(credit(ph[0]))}</a></div>`;
  }

  function wireCarousel(root) {
    const car = root?.querySelector(".car");
    if (!car || car.go) return;
    const track = car.querySelector(".car-track");
    const figs = [...track.children];
    const count = car.querySelector(".car-count");
    const cred = car.querySelector(".car-credit");
    const at = () => Math.round(track.scrollLeft / track.clientWidth);
    const show = () => {
      const i = Math.min(at(), figs.length - 1);
      if (count) count.textContent = `${i + 1} / ${figs.length}`;
      cred.textContent = figs[i].dataset.credit;
      cred.href = figs[i].dataset.link;
    };
    car.go = (step) => {
      const i = (at() + step + figs.length) % figs.length;
      track.scrollTo({ left: i * track.clientWidth, behavior: "smooth" });
    };
    car.querySelector(".prev")?.addEventListener("click", () => car.go(-1));
    car.querySelector(".next")?.addEventListener("click", () => car.go(1));
    track.addEventListener("scroll", () => requestAnimationFrame(show), { passive: true });
  }

  function popupHtml(p) {
    const days = daysOf(p);
    // A suggestion for a meal says which meal, and that it's one of a few to pick from.
    const ideas = (p.ideaFor || []).map((x) => `${x.text}, ${dayBy[x.date]?.label || x.date}`).join("; ");
    const when = p.optional
      ? `<div class="when opt">${icon("circle-dashed")}Optional, not on the plan</div>`
      : ideas
        ? `<div class="when">${icon("utensils")}A suggestion for: ${esc(ideas)}. Pick one of the ${p.ideaFor[0].n}.</div>`
        : days
          ? `<div class="when">${icon("calendar")}On the plan: ${esc(days)}</div>`
          : "";
    return `<div class="pop">${carouselHtml(p)}<div class="pop-body">
      <h3>${esc(p.name)}</h3><div class="city">${esc(p.city || "")}${p.cat ? " · " + esc(CAT_LABEL[p.cat] || p.cat) : ""}</div>
      ${p.tip ? `<div class="tip">${estText(p.tip)}</div>` : ""}
      ${p.info ? `<div class="info">${estText(p.info)}</div>` : ""}
      ${when}
      <div class="links">${p.url ? `<a href="${esc(p.url)}" target="_blank" rel="noopener">${icon("external-link")}Website</a>` : ""}
      <a href="${esc(p.maps)}" target="_blank" rel="noopener">${icon("map-pin")}Google Maps</a></div></div></div>`;
  }

  function tipHtml(p) {
    const ph = p.photos?.[0];
    const line = p.optional ? p.tip || "" : "";
    return `<div class="tipcard c-${p.optional ? "opt" : p.cat}">${ph ? `<img src="${esc(ph.src)}" alt="">` : ""}
      <div class="tc-body"><b>${esc(p.name)}</b><span class="tc-meta">${esc(p.optional ? `${p.city} · Optional, not on the plan` : cardMeta(p))}</span>
      ${line ? `<span class="tc-line">${estText(line)}</span>` : ""}</div></div>`;
  }

  function renderLegend() {
    const planned = data.places.filter((p) => !p.optional);
    const cats = [...new Set(planned.map((p) => p.cat))].sort(
      (a, b) => Object.keys(CAT_LABEL).indexOf(a) - Object.keys(CAT_LABEL).indexOf(b)
    );
    const nOpt = data.places.length - planned.length;
    const el = $("#legend");
    el.innerHTML =
      cats
        .map(
          (c) => `<label><input type="checkbox" data-cat="${c}" checked><span class="sw" style="background:var(--c-${c})"></span>${CAT_LABEL[c] || c}</label>`
        )
        .join("") +
      (nOpt ? `<label title="More places that are not on the plan. Hover one to see what it is."><input type="checkbox" data-opt checked><span class="sw opt"></span>Optional extras (${nOpt})</label>` : "") +
      `<label><span class="sw route"></span>Driving route</label>`;
    el.addEventListener("change", (e) => {
      const c = e.target.dataset.cat;
      if (c) e.target.checked ? hidden.delete(c) : hidden.add(c);
      else if ("opt" in e.target.dataset) showOptional = e.target.checked;
      else return;
      for (const p of data.places) visible(p) ? markers[p.id].addTo(map) : markers[p.id].remove();
      if (selected) selectDay(selected, { keepView: true });
      layoutCards();
      lucide.createIcons();
    });
  }

  function fitAll() {
    const b = L.latLngBounds(data.places.filter((p) => !p.optional).map((p) => [p.lat, p.lon]));
    map.fitBounds(b, { paddingTopLeft: [40, 150], paddingBottomRight: [40, 30] }); // room above for the town cards
  }

  function dayPlaceIds(d) {
    const ids = new Set((d.items || []).flatMap((it) => [it.place, ...(it.options || [])]).filter(Boolean));
    (d.drive || []).forEach((id) => ids.add(id));
    const s = stayFor(d.date);
    if (s) ids.add(s.base);
    return ids;
  }

  function selectDay(date, { keepView = false } = {}) {
    selected = date;
    if (date) {
      const wi = weeks.findIndex((w) => w.includes(date));
      if (wi !== shownWeek && wi >= 0) {
        shownWeek = wi;
        renderStrip();
      }
    }
    document.querySelectorAll(".sday[data-date]").forEach((el) => el.classList.toggle("sel", el.dataset.date === date));
    history.replaceState(null, "", date ? `#day=${date}` : location.pathname);
    for (const [ds, layer] of Object.entries(routes)) {
      layer.setStyle(routeStyle(ds === date, date && ds !== date));
      if (ds === date) layer.bringToFront();
    }
    if (!date) {
      Object.values(markers).forEach((m) => m.getElement()?.firstElementChild?.classList.remove("dim"));
      fitAll();
      layoutCards();
      return;
    }
    const d = data.days.find((x) => x.date === date);
    const ids = dayPlaceIds(d);
    for (const [id, m] of Object.entries(markers)) m.getElement()?.firstElementChild?.classList.toggle("dim", !ids.has(id));
    const pts = [...ids].map((id) => places[id]).filter(Boolean).map((p) => [p.lat, p.lon]);
    let b = pts.length ? L.latLngBounds(pts) : null;
    if (routes[date]) b = b ? b.extend(routes[date].getBounds()) : routes[date].getBounds();
    if (b && !keepView) map.flyToBounds(b, { paddingTopLeft: [50, 140], paddingBottomRight: [50, 30], maxZoom: 15, duration: 0.6 });
    layoutCards();
  }

  function openDay(date) {
    showView("map");
    selectDay(date);
  }

  function focusPlace(id) {
    const m = markers[id];
    if (!m) return;
    showView("map");
    if (!m._map) m.addTo(map);
    map.flyTo(m.getLatLng(), Math.max(map.getZoom(), 15), { duration: 0.6 });
    setTimeout(() => m.openPopup(), 650);
  }

  /* ---------- plan: week grid, days as columns (mirrors the Itinerary tab of the sheet) ---------- */
  const FIRST_HOUR = 8, LAST_HOUR = 23;
  const slotOf = (t) => Math.max(FIRST_HOUR, Math.min(parseInt(t, 10), LAST_HOUR)) - FIRST_HOUR;
  function endSlotOf(it) {
    const s = slotOf(it.t);
    if (!it.end) return s;
    let [h, m] = it.end.split(":").map(Number);
    if (h === 0) h = 24;
    const lastH = m === 0 ? h - 1 : h;
    return Math.max(s, Math.min(lastH, LAST_HOUR) - FIRST_HOUR);
  }
  function blocksOf(d) {
    const out = [];
    for (const it of d.items || []) {
      if (!it.t) continue;
      const s = slotOf(it.t), e = endSlotOf(it);
      const prev = out[out.length - 1];
      if (prev && s === prev.s) {
        prev.items.push(it); // same starting hour: share the block
        prev.e = Math.max(prev.e, e);
      } else {
        if (prev && s <= prev.e) prev.e = s - 1; // back-to-back: each item keeps its own block
        out.push({ s, e: Math.max(s, e), items: [it] });
      }
    }
    return out;
  }

  function weekTable(w, wi) {
    const days = w.map((ds) => dayBy[ds]);
    const head = w
      .map((ds) => {
        const dt = dateOf(ds);
        const on = dayBy[ds];
        return `<th class="${on ? "" : "off"}">${on ? `<button class="dayjump" data-date="${ds}" title="Show on the map">` : "<span>"}
          <span class="wd">${dt.toLocaleDateString("en-US", { weekday: "long" }).toUpperCase()}</span>
          <span class="dt">${dt.getMonth() + 1}/${dt.getDate()}/${String(dt.getFullYear()).slice(2)}</span>${on ? "</button>" : "</span>"}</th>`;
      })
      .join("");
    const row = (label, cls, cell) =>
      `<tr class="${cls}"><th>${label}</th>${days.map((d) => (d ? `<td>${cell(d)}</td>` : '<td class="off"></td>')).join("")}</tr>`;

    const car = (d) => (d.car ? `<b>${esc(d.car.text)}</b>${costConf(d.car.booking)}` : "");
    const flights = (d) => {
      if (!d.flights) return "";
      const fb = d.flights.find((x) => x.booking);
      return `<b>${d.flights.map((x) => esc(x.text)).join("<br>")}</b>${fb ? costConf(fb.booking) : ""}`;
    };
    const drive = (d) =>
      d.route
        ? `<b>${d.route.time} driving, ${d.route.km} km</b><span class="muted">${d.drive.map((id) => esc(places[id].short || places[id].name)).join(" → ")}</span>
           <a class="gm" href="${esc(d.route.maps)}" target="_blank" rel="noopener">Open in Google Maps</a>`
        : "";
    const acc = (d) => {
      const s = stayFor(d.date);
      if (!s) return d.sleep ? `<span class="muted"><i>${esc(d.sleep)}</i></span>` : "";
      const h = places[s.base];
      const n = Math.round((dateOf(d.date) - dateOf(s.checkin)) / 864e5);
      return `<b>${esc(h.name)}</b><span class="muted">Hotel to pick · ${esc(s.area || "")}</span>${
        n === 0 ? costConf(s.booking).replace("</span>", ` · ${s.nights} nights</span>`) : `<span class="muted">night ${n + 1} of ${s.nights}</span>`
      }`;
    };

    // Activity slots with rowspans
    const nSlots = LAST_HOUR - FIRST_HOUR + 1;
    const grid = days.map((d) => {
      const cells = new Array(nSlots).fill(null);
      if (!d) return cells.map(() => ({ off: true }));
      for (const b of blocksOf(d)) {
        cells[b.s] = { block: b };
        for (let i = b.s + 1; i <= b.e; i++) cells[i] = { skip: true };
      }
      return cells.map((c) => c || { empty: true, grey: !!d.grey_rest });
    });
    let slots = "";
    for (let i = 0; i < nSlots; i++) {
      const h = FIRST_HOUR + i;
      slots += `<tr class="slot${i === 0 ? " first" : ""}"><th>${h < LAST_HOUR ? `${h}-${h + 1}` : `${LAST_HOUR}+`}</th>`;
      grid.forEach((cells) => {
        const c = cells[i];
        if (c.skip) return;
        if (c.off || c.grey) return (slots += '<td class="off"></td>');
        if (c.empty) return (slots += "<td></td>");
        const b = c.block;
        const bid = (b.items.find((it) => it.booking) || {}).booking;
        const isBooked = bid && bookings[bid]?.status === "Booked";
        const kind = isBooked ? "booked" : b.items[0].kind;
        const lines = b.items
          .map((it) => `<span class="ln"><time>${esc(it.t)}${it.end ? "–" + esc(it.end) : ""}</time> ${itemHtml(it)}</span>`)
          .join("");
        slots += `<td class="blk k-${esc(kind)}" rowspan="${b.e - b.s + 1}">${lines}${bid ? costConf(bid) : ""}</td>`;
      });
      slots += "</tr>";
    }

    return `<section class="week">
      <h2>Week ${wi + 1} <span>${fmtShort(w[0])} – ${fmtShort(w[6])}</span></h2>
      <div class="wkscroll"><table class="wk">
        <colgroup><col class="lab">${"<col>".repeat(7)}</colgroup>
        <thead><tr><th></th>${head}</tr></thead>
        <tbody>
          ${row("CAR RENTAL", "sec", car)}
          ${row("FLIGHTS", "", flights)}
          ${row("DRIVE", "", drive)}
          ${row("ACCOMMODATION", "sec", acc)}
          <tr class="sec act"><th>ACTIVITY</th>${days.map((d) => `<td class="${d ? "" : "off"}"></td>`).join("")}</tr>
          ${slots}
          ${row("RESTAURANTS", "sec", (d) => estText(d.eat || ""))}
          ${row("NOTES", "", (d) => (d.notes ? `<i>${esc(d.notes)}</i>` : ""))}
        </tbody>
      </table></div>
    </section>`;
  }

  function renderPlan() {
    const legend = [
      ["museum", "Museum"], ["sight", "Sight / walk"], ["food", "Meal"], ["drive", "Drive / transit"], ["booked", "Booked"], ["off", "Not on the trip"],
    ].map(([k, l]) => `<span class="lg k-${k}">${l}</span>`).join("");
    $("#plan").innerHTML = `<div class="plan-head"><div><h2>Itinerary</h2><p class="lede">${esc(data.planNote || "")}</p></div>
      <div class="legend-row">${legend}</div></div>${weeks.map(weekTable).join("")}`;
    $("#plan").addEventListener("click", (e) => {
      const a = e.target.closest("a.place");
      if (a) {
        e.preventDefault();
        focusPlace(a.dataset.place);
        return;
      }
      const b = e.target.closest(".dayjump");
      if (b) openDay(b.dataset.date);
    });
  }

  /* ---------- bookings ---------- */
  function statusTag(st) {
    if (!st) return "";
    const cls = st === "Booked" ? "booked" : st === "To book" ? "book" : st === "To pick" ? "pick" : "neutral";
    return `<span class="tag ${cls}">${esc(st)}</span>`;
  }

  function renderBookings() {
    const groups = {};
    for (const b of data.bookings) (groups[b.cat] ||= []).push(b);
    // Optional items stay out of the total, as in the Sheet's Budget tab.
    const totals = {};
    let body = "";
    for (const [cat, list] of Object.entries(groups)) {
      body += `<tr class="group-row"><td colspan="7">${esc(cat)}</td></tr>`;
      for (const b of list) {
        if (typeof b.cost === "number" && b.status !== "Optional") totals[b.cur] = (totals[b.cur] || 0) + b.cost;
        const day = data.days.find((d) => d.date === b.day);
        body += `<tr>
          <td class="c-what"><span class="what">${esc(b.label)}</span>${b.note ? `<span class="line muted">${estText(b.note)}</span>` : ""}</td>
          <td class="c-day muted">${day ? esc(day.label) : ""}</td>
          <td class="c-by muted">${esc(b.bookBy || "")}</td>
          <td class="c-st">${statusTag(b.status)}</td>
          <td class="c-conf">${esc(b.conf || "")}</td>
          <td class="c-cost num">${typeof b.cost === "number" ? price(b) : b.status !== "Optional" && b.status !== "Walk-in" ? '<span class="muted">no price yet</span>' : ""}</td>
          <td class="c-link">${b.url ? `<a href="${esc(b.url)}" target="_blank" rel="noopener" title="Open booking page">${icon("external-link")}</a>` : ""}</td></tr>`;
      }
    }
    const usd = (totals.USD || 0) + (totals.EUR || 0) * data.fx.usdPerEur;
    const parts = Object.entries(totals).map(([c, n], i) => `<span class="line">${i ? "+ " : ""}<i class="est">${money(n, c)}</i></span>`).join("");
    // Rows with no price yet (the hotels, until they're picked) are named, not counted as zero.
    const unpriced = data.bookings.filter((b) => typeof b.cost !== "number" && b.status !== "Optional" && b.status !== "Walk-in");
    const NAMES = { Accommodation: "hotels", Flights: "flights" };
    const noPrice = [...new Set(unpriced.map((b) => NAMES[b.cat] || b.cat.toLowerCase()))];
    const left = ["optional items", ...(noPrice.length ? [`${noPrice.join(" and ")} (no price until you add them)`] : [])];
    const foot = `<tr class="total"><td class="c-what" colspan="5">Estimated total for ${data.travelers}
        <span class="line muted">Not included: ${left.join(", ")}. Dollars at ${data.fx.usdPerEur} per euro.</span></td>
      <td class="c-cost num">${parts}<span class="line muted">≈ <i class="est">${money(usd, "USD")}</i></span></td><td class="c-link"></td></tr>`;
    $("#bookings").innerHTML = `<h2>Bookings and costs</h2>
      <p class="lede">${esc(data.bookingsNote || "")}</p>
      <table class="grid bk"><thead><tr><th class="c-what">What</th><th class="c-day">Day</th><th class="c-by">Book by</th><th class="c-st">Status</th><th class="c-conf">Confirmation</th><th class="c-cost num">Cost</th><th class="c-link"></th></tr></thead>
      <tbody>${body}</tbody><tfoot>${foot}</tfoot></table>`;
  }

  /* ---------- views + theme ---------- */
  function setPhotos(on) {
    showPhotos = on;
    document.documentElement.classList.toggle("no-photos", !on);
    const b = $("#photos");
    b.setAttribute("aria-pressed", String(on));
    b.title = on ? "Hide the photos: just the route, the pins and the days" : "Show the photos again";
    b.innerHTML = `${icon(on ? "image" : "image-off")}<span>Photos</span>`;
    try { localStorage.setItem("travels.photos", on ? "" : "off"); } catch {}
    if (map) layoutCards();
    lucide.createIcons();
  }

  function showView(v) {
    $("#photos").hidden = v !== "map"; // the photos switch only does something on the map
    document.querySelectorAll(".tabs button").forEach((b) => b.setAttribute("aria-selected", b.dataset.view === v));
    document.querySelectorAll(".view").forEach((el) => el.classList.toggle("on", el.id === `v-${v}`));
    if (v === "map") setTimeout(() => map.invalidateSize(), 0);
  }

  function setTheme(t) {
    document.documentElement.dataset.theme = t;
    localStorage.setItem("travels-theme", t);
    tiles?.setUrl(tileUrl());
    $("#theme").innerHTML = icon(t === "dark" ? "sun" : "moon");
    $("#theme").title = t === "dark" ? "Light mode" : "Dark mode";
    for (const [ds, layer] of Object.entries(routes)) layer.setStyle(routeStyle(ds === selected, selected && ds !== selected));
    lucide.createIcons();
  }

  // Photos from restaurants' own sites load from there; if one stops loading, drop it quietly.
  document.addEventListener(
    "error",
    (e) => {
      const img = e.target;
      if (img.tagName !== "IMG") return;
      const fig = img.closest(".car figure");
      if (fig) {
        const car = fig.closest(".car");
        fig.remove();
        const left = car.querySelectorAll("figure").length;
        if (!left) car.remove();
        else if (car.querySelector(".car-count")) car.querySelector(".car-count").textContent = `1 / ${left}`;
      } else if (img.closest(".mcard, .tipcard")) img.style.visibility = "hidden";
    },
    true
  );

  async function main() {
    data = await (await fetch("data.json", { cache: "no-cache" })).json();
    // Links to your own copies (Drive sheet and folder) live in local.json, which is not committed.
    try {
      const local = await fetch("local.json", { cache: "no-cache" });
      if (local.ok) Object.assign(data, await local.json());
    } catch {}
    data.places.forEach((p) => (places[p.id] = p));
    data.bookings.forEach((b) => (bookings[b.id] = b));
    data.days.forEach((d) => (dayBy[d.date] = d));
    weeks = weeksOf(data.days);
    renderHeader();
    renderStrip();
    wireStrip();
    renderPlan();
    renderBookings();
    initMap();
    const saved = localStorage.getItem("travels-theme");
    setTheme(saved || (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"));
    $("#theme").addEventListener("click", () => setTheme(document.documentElement.dataset.theme === "dark" ? "light" : "dark"));
    let photosOff = false;
    try { photosOff = localStorage.getItem("travels.photos") === "off"; } catch {}
    setPhotos(!photosOff);
    $("#photos").addEventListener("click", () => setPhotos(!showPhotos));
    document.querySelectorAll(".tabs button").forEach((b) => b.addEventListener("click", () => showView(b.dataset.view)));
    const m = location.hash.match(/day=(\d{4}-\d{2}-\d{2})/);
    const v = location.hash.match(/view=(map|plan|bookings)/);
    if (m) openDay(m[1]);
    else if (v) showView(v[1]);
    lucide.createIcons();
  }

  main().catch((err) => {
    document.body.innerHTML = `<pre style="padding:24px">Could not load data.json: ${esc(err.message)}\nRun the build (see README) and serve this folder over http.</pre>`;
  });
})();
