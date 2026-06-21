const WORKBOOK_URL = "data/eFotograf-objava-seznama-na-spletu_11.6.26.xlsx";
const COORDINATES_URL = "data/location-coordinates.json";

const MUNICIPALITY_ALIASES = {
  Ljubjana: "Ljubljana",
  "Rače-Fram": "Rače - Fram",
  "Gorenja vas": "Gorenja vas - Poljane",
  "Izola-Isola": "Izola",
  "Šentilj v Slov. goricah": "Šentilj",
  "Šempeter - Vrtojba": "Šempeter-Vrtojba",
  "Renče - Vogrsko": "Renče-Vogrsko",
  "Hrpelje - Kozina": "Hrpelje-Kozina",
  "Miklavž na Dravskem polju": "Miklavž na Dravskem Polju",
};

const state = {
  photographers: [],
  coordinates: {},
  filtered: [],
  visibleRows: [],
  markers: new Map(),
  markerLayer: null,
  map: null,
};

const elements = {
  visibleCount: document.querySelector("#visibleCount"),
  totalCount: document.querySelector("#totalCount"),
  locationCount: document.querySelector("#locationCount"),
  municipalityCount: document.querySelector("#municipalityCount"),
  searchInput: document.querySelector("#searchInput"),
  municipalitySelect: document.querySelector("#municipalitySelect"),
  clearButton: document.querySelector("#clearButton"),
  fitButton: document.querySelector("#fitButton"),
  resultList: document.querySelector("#resultList"),
  status: document.querySelector("#status"),
  activeMunicipality: document.querySelector("#activeMunicipality"),
};

init();

async function init() {
  createMap();
  wireControls();

  try {
    const [rows, coordinates] = await Promise.all([loadWorkbook(), loadCoordinates()]);
    state.photographers = rows;
    state.coordinates = coordinates;
    populateMunicipalitySelect(rows);
    applyFilters();
    setStatus("");
  } catch (error) {
    console.error(error);
    setStatus("The data could not be loaded. Check that the Excel file and coordinate cache are available.");
  }
}

function createMap() {
  state.map = L.map("map", {
    zoomControl: true,
    scrollWheelZoom: true,
  }).setView([46.12, 14.82], 8);

  L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
    maxZoom: 19,
    attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors',
  }).addTo(state.map);

  state.markerLayer = createMarkerLayer().addTo(state.map);
  state.map.on("moveend", syncSidebarToMap);
}

function createMarkerLayer() {
  if (!L.markerClusterGroup) {
    return L.layerGroup();
  }

  return L.markerClusterGroup({
    chunkedLoading: true,
    disableClusteringAtZoom: 13,
    maxClusterRadius: (zoom) => {
      if (zoom <= 8) return 72;
      if (zoom <= 10) return 54;
      return 36;
    },
    showCoverageOnHover: false,
    spiderfyOnMaxZoom: true,
    iconCreateFunction: createClusterIcon,
  });
}

function wireControls() {
  elements.searchInput.addEventListener("input", applyFilters);
  elements.municipalitySelect.addEventListener("change", applyFilters);
  elements.clearButton.addEventListener("click", () => {
    showAllProviders();
  });
  elements.fitButton.addEventListener("click", fitVisibleMarkers);
  elements.activeMunicipality.addEventListener("click", showAllProviders);
}

function showAllProviders() {
  elements.searchInput.value = "";
  elements.municipalitySelect.value = "";
  applyFilters();
}

async function loadWorkbook() {
  const response = await fetch(WORKBOOK_URL);
  if (!response.ok) {
    throw new Error(`Workbook request failed: ${response.status}`);
  }

  const buffer = await response.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "", raw: false });

  return rows
    .map((row, index) => normalizeRow(row, index))
    .filter((row) => row.company || row.firstName || row.lastName || row.address);
}

async function loadCoordinates() {
  const response = await fetch(COORDINATES_URL);
  if (!response.ok) {
    throw new Error(`Coordinate request failed: ${response.status}`);
  }
  return response.json();
}

function normalizeRow(row, index) {
  const municipality = clean(row["OBČINA"]);
  const normalizedMunicipality = normalizeMunicipality(municipality);
  const firstName = clean(row["IME FOTOGRAFA"]);
  const lastName = clean(row["PRIIMEK FOTOGRAFA"]);
  const company = clean(row["FIRMA FOTOGRAFA"]);
  const address = clean(row["NASLOV"]);
  const registrationNumber = clean(row["MATIČNA ŠTEVILKA"]);
  const locationKey = createLocationKey(normalizedMunicipality, address);

  return {
    id: `${registrationNumber || "row"}-${index}`,
    registrationNumber,
    company,
    firstName,
    lastName,
    fullName: [firstName, lastName].filter(Boolean).join(" "),
    municipality,
    normalizedMunicipality,
    address,
    locationKey,
    searchText: [company, firstName, lastName, municipality, normalizedMunicipality, address, registrationNumber]
      .join(" ")
      .toLocaleLowerCase("sl-SI"),
  };
}

function clean(value) {
  return String(value ?? "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function normalizeMunicipality(value) {
  return MUNICIPALITY_ALIASES[value] || value;
}

function createLocationKey(municipality, address) {
  return `${municipality}||${address}`;
}

function populateMunicipalitySelect(rows) {
  const municipalities = [...new Set(rows.map((row) => row.normalizedMunicipality).filter(Boolean))].sort((a, b) =>
    a.localeCompare(b, "sl"),
  );

  for (const municipality of municipalities) {
    const option = document.createElement("option");
    option.value = municipality;
    option.textContent = municipality;
    elements.municipalitySelect.append(option);
  }
}

function applyFilters() {
  const query = elements.searchInput.value.trim().toLocaleLowerCase("sl-SI");
  const municipality = elements.municipalitySelect.value;

  state.filtered = state.photographers.filter((row) => {
    const matchesSearch = !query || row.searchText.includes(query);
    const matchesMunicipality = !municipality || row.normalizedMunicipality === municipality;
    return matchesSearch && matchesMunicipality;
  });

  elements.activeMunicipality.textContent = municipality || "All areas";
  renderMarkers();
  syncSidebarToMap();
}

function renderStats() {
  const municipalityCount = new Set(state.visibleRows.map((row) => row.normalizedMunicipality).filter(Boolean)).size;
  const locationCount = new Set(state.visibleRows.map((row) => row.locationKey).filter((key) => state.coordinates[key]))
    .size;
  elements.visibleCount.textContent = state.visibleRows.length.toLocaleString("sl-SI");
  elements.totalCount.textContent = state.photographers.length.toLocaleString("sl-SI");
  elements.locationCount.textContent = locationCount.toLocaleString("sl-SI");
  elements.municipalityCount.textContent = municipalityCount.toLocaleString("sl-SI");
}

function syncSidebarToMap() {
  state.visibleRows = getRowsInsideMapBounds(state.filtered);
  renderStats();
  renderList();
}

function getRowsInsideMapBounds(rows) {
  if (!state.map) {
    return rows;
  }

  const bounds = state.map.getBounds();
  return rows.filter((row) => {
    const point = state.coordinates[row.locationKey];
    return point?.lat && point?.lon && bounds.contains(L.latLng(point.lat, point.lon));
  });
}

function renderMarkers() {
  state.markerLayer.clearLayers();
  state.markers.clear();

  const groups = groupByMapLocation(state.filtered);
  const counts = [...groups.values()].map((items) => items.length);
  const maxCount = Math.max(1, ...counts);
  const bounds = [];
  const missing = state.filtered
    .filter((item) => !state.coordinates[item.locationKey]?.lat || !state.coordinates[item.locationKey]?.lon)
    .map((item) => item.address || item.normalizedMunicipality);
  let fallbackCount = 0;

  for (const [coordinateKey, items] of groups) {
    const point = state.coordinates[items[0].locationKey];
    if (!point?.lat || !point?.lon) {
      missing.push(items[0].address || items[0].normalizedMunicipality);
      continue;
    }
    fallbackCount += items.filter((item) => state.coordinates[item.locationKey]?.missingExactAddress).length;

    const marker = L.marker([point.lat, point.lon], {
      icon: createMarkerIcon(items.length, maxCount),
      title: createMarkerTitle(items),
    }).bindPopup(createPopup(items));

    state.markerLayer.addLayer(marker);
    state.markers.set(coordinateKey, marker);
    for (const item of items) {
      state.markers.set(item.locationKey, marker);
    }
    bounds.push([point.lat, point.lon]);
  }

  if (missing.length) {
    setStatus(`No coordinate cache for: ${missing.join(", ")}`);
  } else if (fallbackCount) {
    setStatus(`${fallbackCount} shown provider${fallbackCount === 1 ? "" : "s"} use municipality fallback coordinates.`);
  } else {
    setStatus("");
  }

  if (bounds.length) {
    state.map.fitBounds(bounds, { padding: [34, 34], maxZoom: 13 });
  }
}

function groupByMapLocation(rows) {
  const groups = new Map();
  for (const row of rows) {
    const point = state.coordinates[row.locationKey];
    if (!point?.lat || !point?.lon) {
      continue;
    }
    const key = `${Number(point.lat).toFixed(6)},${Number(point.lon).toFixed(6)}`;
    if (!groups.has(key)) {
      groups.set(key, []);
    }
    groups.get(key).push(row);
  }
  return new Map(
    [...groups.entries()].sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0], "sl")),
  );
}

function createMarkerIcon(count, maxCount) {
  const size = count === 1 ? 18 : Math.round(22 + (count / maxCount) * 18);
  const color = count >= 10 ? "var(--coral)" : count >= 4 ? "var(--teal)" : "var(--green)";
  const label = count === 1 ? "" : count;

  return L.divIcon({
    className: "",
    html: `<div class="provider-marker" style="--marker-size:${size}px;--marker-color:${color}">${label}</div>`,
    iconSize: [size, size],
    iconAnchor: [size / 2, size / 2],
    popupAnchor: [0, -size / 2],
  });
}

function createClusterIcon(cluster) {
  const count = cluster.getChildCount();
  const size = count >= 50 ? 54 : count >= 20 ? 48 : count >= 10 ? 42 : 36;
  const tone = count >= 50 ? "large" : count >= 20 ? "medium" : "small";

  return L.divIcon({
    className: "",
    html: `<div class="cluster-marker cluster-marker-${tone}" style="--cluster-size:${size}px">${count}</div>`,
    iconSize: [size, size],
    iconAnchor: [size / 2, size / 2],
  });
}

function createMarkerTitle(items) {
  const locationCount = new Set(items.map((item) => item.locationKey)).size;
  if (locationCount === 1) {
    return `${items[0].address}: ${items.length}`;
  }
  return `${locationCount} locations: ${items.length} providers`;
}

function createPopup(items) {
  const locationCount = new Set(items.map((item) => item.locationKey)).size;
  const first = items[0];
  const title = locationCount === 1 ? first.address : `${locationCount} locations at this point`;
  const subtitle = locationCount === 1 ? first.normalizedMunicipality : `${items.length} providers`;
  const preview = items.slice(0, 8);
  const more = items.length - preview.length;
  const list = preview
    .map(
      (item) =>
        `<li>
          <strong>${escapeHtml(item.fullName || "Unnamed photographer")}</strong>
          <span class="popup-company">${escapeHtml(item.company || "No company name")}</span>
          <small>${escapeHtml(item.address)}, ${escapeHtml(item.normalizedMunicipality)}</small>
        </li>`,
    )
    .join("");

  return `
    <p class="popup-title">${escapeHtml(title)}</p>
    <p class="popup-count">${escapeHtml(subtitle)}</p>
    <ol class="popup-list">${list}</ol>
    ${more > 0 ? `<p class="popup-count">+ ${more} more in the list</p>` : ""}
  `;
}

function renderList() {
  elements.resultList.replaceChildren();

  if (!state.filtered.length) {
    const empty = document.createElement("p");
    empty.className = "empty-state";
    empty.textContent = "No providers match the current filters.";
    elements.resultList.append(empty);
    return;
  }

  if (!state.visibleRows.length) {
    const empty = document.createElement("p");
    empty.className = "empty-state";
    empty.textContent = "No providers are visible in the current map view.";
    elements.resultList.append(empty);
    return;
  }

  const sortedRows = [...state.visibleRows].sort((a, b) => {
    return (
      a.normalizedMunicipality.localeCompare(b.normalizedMunicipality, "sl") ||
      a.lastName.localeCompare(b.lastName, "sl") ||
      a.firstName.localeCompare(b.firstName, "sl")
    );
  });

  const fragment = document.createDocumentFragment();
  for (const row of sortedRows) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = "result-card";
    card.innerHTML = `
      <strong>${escapeHtml(row.fullName || "Unnamed photographer")}</strong>
      <p class="company">${escapeHtml(row.company || "No company name")}</p>
      <span class="meta">
        <span>${escapeHtml(row.address || "No address")}</span>
        <span>${escapeHtml(row.normalizedMunicipality || "No municipality")}</span>
      </span>
    `;
    card.addEventListener("click", () => focusLocation(row.locationKey));
    fragment.append(card);
  }

  elements.resultList.append(fragment);
}

function focusLocation(locationKey) {
  const marker = state.markers.get(locationKey);
  const point = state.coordinates[locationKey];
  if (!marker || !point) {
    return;
  }

  state.map.setView([point.lat, point.lon], 16, { animate: true });
  marker.openPopup();
}

function fitVisibleMarkers() {
  const bounds = [];
  for (const marker of new Set(state.markers.values())) {
    bounds.push(marker.getLatLng());
  }
  if (bounds.length) {
    state.map.fitBounds(bounds, { padding: [34, 34], maxZoom: 13 });
  }
}

function setStatus(message) {
  elements.status.textContent = message;
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
