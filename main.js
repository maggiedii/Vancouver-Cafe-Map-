import "./style.css";
import esriConfig from "@arcgis/core/config.js";
import FeatureLayer from "@arcgis/core/layers/FeatureLayer.js";
import Graphic from "@arcgis/core/Graphic.js";
import "@arcgis/map-components/main.css";

// Vite reads this value from .env.local.
// The variable name MUST start with VITE_ so browser code can access it.
const arcgisApiKey = import.meta.env.VITE_ARCGIS_API_KEY;

const statusMessageEl = document.querySelector("#statusMessage");
const selectedCafeCardEl = document.querySelector("#selectedCafeCard");
const mapPanelEl = document.querySelector(".map-panel");
const mapElement = document.querySelector("#mapEl");
const disabilityParkingFilterEl = document.querySelector("#disabilityParkingFilter");
const parkingMeterFilterEl = document.querySelector("#parkingMeterFilter");
const transitAccessFilterEl = document.querySelector("#transitAccessFilter");
const basemapModeSelectEl = document.querySelector("#basemapModeSelect");

const BASEMAP_BY_MODE = {
  topographic: "topo-vector",
  satellite: "satellite",
  hybrid: "hybrid",
  traffic: "arcgis/navigation",
};

function setStatusMessage(message) {
  statusMessageEl.textContent = message;
}

function renderMapErrorCard(title, message) {
  mapPanelEl.innerHTML = `
    <div class="message-card">
      <h2>${title}</h2>
      <p>${message}</p>
    </div>
  `;
}

function formatVerifiedDate(dateValue) {
  if (!dateValue) return "Not available";
  const parsed = new Date(dateValue);
  if (Number.isNaN(parsed.getTime())) return String(dateValue);
  return parsed.toISOString().slice(0, 10);
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function parseBinaryFlag(value) {
  return value === true || value === 1 || value === "1" ? 1 : 0;
}

function parseNullableNumber(value) {
  if (value === null || value === undefined || value === "") return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : null;
}

function renderEmptyCafeCard() {
  selectedCafeCardEl.innerHTML = `
    <p class="empty-card-message">Click a cafe marker to see details.</p>
  `;
}

function renderCafeCard(attributes) {
  const name = attributes.display_name || "Unnamed cafe";
  const address = attributes.street_address || "Address not available";
  const verified = formatVerifiedDate(attributes.last_verified_date);

  selectedCafeCardEl.innerHTML = `
    <h3>${escapeHtml(name)}</h3>
    <div class="detail-row">
      <span class="detail-label">Address</span>
      <span class="detail-value">${escapeHtml(address)}</span>
    </div>
    <div class="detail-row">
      <span class="detail-label">Last verified</span>
      <span class="detail-value">${escapeHtml(verified)}</span>
    </div>
  `;
}

async function loadJsonFromCandidates(label, candidates) {
  const tried = [];
  for (const path of candidates) {
    tried.push(path);
    try {
      const response = await fetch(path, { cache: "no-store" });
      if (response.ok) {
        const data = await response.json();
        if (!Array.isArray(data)) {
          throw new Error(`${label} is not a JSON array.`);
        }
        return data;
      }
    } catch {
      // Try next candidate.
    }
  }
  throw new Error(`Could not load ${label}. Tried: ${tried.join(", ")}`);
}

function createAmenityLayer({ rows, layerId, title, color, size }) {
  const graphics = rows
    .map((row) => ({
      ...row,
      latitude: Number(row.latitude),
      longitude: Number(row.longitude),
    }))
    .filter((row) => Number.isFinite(row.latitude) && Number.isFinite(row.longitude))
    .map(
      (row, index) =>
        new Graphic({
          geometry: {
            type: "point",
            latitude: row.latitude,
            longitude: row.longitude,
          },
          attributes: {
            objectId: index + 1,
            id: String(row.id || ""),
            name_or_label: String(row.name_or_label || ""),
          },
        }),
    );

  return new FeatureLayer({
    id: layerId,
    title,
    source: graphics,
    objectIdField: "objectId",
    outFields: ["*"],
    geometryType: "point",
    spatialReference: { wkid: 4326 },
    fields: [
      { name: "objectId", alias: "Object ID", type: "oid" },
      { name: "id", alias: "ID", type: "string" },
      { name: "name_or_label", alias: "Label", type: "string" },
    ],
    renderer: {
      type: "simple",
      symbol: {
        type: "simple-marker",
        style: "circle",
        color,
        size,
        outline: {
          color: "#fdf4ea",
          width: 1,
        },
      },
    },
    popupTemplate: {
      title,
      content: "{name_or_label}",
    },
  });
}

renderEmptyCafeCard();

// If the key is missing, show a friendly setup message and stop.
if (!arcgisApiKey) {
  setStatusMessage("ArcGIS API key is missing.");
  renderMapErrorCard(
    "Map setup needed",
    "Add VITE_ARCGIS_API_KEY=YOUR_KEY_HERE to .env.local, then restart Vite.",
  );
  throw new Error("Missing VITE_ARCGIS_API_KEY in .env.local");
}

// Set your key for the ArcGIS Maps SDK.
// Never hardcode a real key directly in this file.
esriConfig.apiKey = arcgisApiKey;

// Load only the ArcGIS web components we need for this beginner project.
await import("@arcgis/map-components/components/arcgis-map");
await import("@arcgis/map-components/components/arcgis-zoom");

// Wait until the ArcGIS map view is fully ready before adding layers.
await mapElement.viewOnReady();
const view = mapElement.view;

const dataPaths = (fileName) => [`${import.meta.env.BASE_URL}data/${fileName}`, `/data/${fileName}`];

let cafes = [];
let disabilityParkingPoints = [];
let parkingMeterPoints = [];
let rapidTransitPoints = [];

try {
  [cafes, disabilityParkingPoints, parkingMeterPoints, rapidTransitPoints] = await Promise.all([
    loadJsonFromCandidates("cafes_map.json", dataPaths("cafes_map.json")),
    loadJsonFromCandidates("disability_parking_points.json", dataPaths("disability_parking_points.json")),
    loadJsonFromCandidates("parking_meter_points.json", dataPaths("parking_meter_points.json")),
    loadJsonFromCandidates("rapid_transit_points.json", dataPaths("rapid_transit_points.json")),
  ]);
} catch (error) {
  setStatusMessage("Map data files are missing.");
  renderMapErrorCard(
    "Data files not found",
    "Run python3 scripts/prepare_cafes_for_map.py, then restart Vite.",
  );
  throw error;
}

if (!Array.isArray(cafes) || cafes.length === 0) {
  setStatusMessage("Cafe data loaded, but no open rows were found.");
  renderMapErrorCard(
    "No open cafes found",
    "Check artifacts/cafes_removed_or_uncertain_march_2026.csv and run the data prep script again.",
  );
  throw new Error("No cafe rows were found in /data/cafes_map.json");
}

// Turn each cafe row into one map point.
const cafeGraphics = cafes
  .map((cafe) => ({
    ...cafe,
    latitude: Number(cafe.latitude),
    longitude: Number(cafe.longitude),
    outlet_score: Number(cafe.outlet_score) || 0,
  }))
  .filter((cafe) => Number.isFinite(cafe.latitude) && Number.isFinite(cafe.longitude))
  .map(
    (cafe, index) =>
      new Graphic({
        geometry: {
          type: "point",
          latitude: cafe.latitude,
          longitude: cafe.longitude,
        },
        attributes: {
          objectId: index + 1,
          cafe_id: cafe.cafe_id,
          display_name: cafe.display_name,
          street_address: cafe.street_address,
          outlet_score: cafe.outlet_score,
          last_verified_date: cafe.last_verified_date || "Not available",
          has_disability_parking_nearby: parseBinaryFlag(cafe.has_disability_parking_nearby),
          has_parking_meter_nearby: parseBinaryFlag(cafe.has_parking_meter_nearby),
          has_rapid_transit_nearby: parseBinaryFlag(cafe.has_rapid_transit_nearby),
          nearest_disability_parking_m: parseNullableNumber(cafe.nearest_disability_parking_m),
          nearest_parking_meter_m: parseNullableNumber(cafe.nearest_parking_meter_m),
          nearest_rapid_transit_m: parseNullableNumber(cafe.nearest_rapid_transit_m),
          open_status: String(cafe.open_status || "open"),
          open_status_extractdate: String(cafe.open_status_extractdate || ""),
        },
      }),
  );

if (cafeGraphics.length === 0) {
  setStatusMessage("Open cafe data is present, but coordinates are missing.");
  renderMapErrorCard(
    "No valid cafe map points",
    "The data file loaded, but no open rows had valid coordinates.",
  );
  throw new Error("Loaded cafes_map.json, but no open rows had valid coordinates.");
}

const cafeLayer = new FeatureLayer({
  id: "cafes-layer",
  source: cafeGraphics,
  objectIdField: "objectId",
  outFields: ["*"],
  geometryType: "point",
  spatialReference: { wkid: 4326 },
  fields: [
    { name: "objectId", alias: "Object ID", type: "oid" },
    { name: "cafe_id", alias: "Cafe ID", type: "string" },
    { name: "display_name", alias: "Cafe Name", type: "string" },
    { name: "street_address", alias: "Address", type: "string" },
    { name: "outlet_score", alias: "Outlet Score", type: "double" },
    { name: "last_verified_date", alias: "Last Verified", type: "string" },
    { name: "has_disability_parking_nearby", alias: "Disability Parking Nearby", type: "integer" },
    { name: "has_parking_meter_nearby", alias: "Parking Meter Nearby", type: "integer" },
    { name: "has_rapid_transit_nearby", alias: "Rapid Transit Nearby", type: "integer" },
    { name: "nearest_disability_parking_m", alias: "Nearest Disability Parking (m)", type: "double" },
    { name: "nearest_parking_meter_m", alias: "Nearest Parking Meter (m)", type: "double" },
    { name: "nearest_rapid_transit_m", alias: "Nearest Rapid Transit (m)", type: "double" },
    { name: "open_status", alias: "Open Status", type: "string" },
    { name: "open_status_extractdate", alias: "Open Status Extract Date", type: "string" },
  ],
  renderer: {
    type: "simple",
    symbol: {
      type: "simple-marker",
      style: "circle",
      color: "#a4907c",
      size: 10,
      outline: {
        color: "#fff7ed",
        width: 1.2,
      },
    },
  },
  popupTemplate: {
    title: "{display_name}",
    content: ({ graphic }) => {
      const name = graphic.attributes.display_name || "Unnamed cafe";
      const address = graphic.attributes.street_address || "Address not available";
      const verified = formatVerifiedDate(graphic.attributes.last_verified_date);

      return `
        <div style="font-family: Avenir Next, Segoe UI, Trebuchet MS, sans-serif; color: #3e342c; line-height: 1.4;">
          <div style="font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.08em; color: #7d6a57;">Cafe name</div>
          <div style="font-size: 1rem; font-weight: 700; margin-bottom: 0.55rem;">${escapeHtml(name)}</div>
          <div style="font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.08em; color: #7d6a57;">Address</div>
          <div style="margin-bottom: 0.55rem;">${escapeHtml(address)}</div>
          <div style="font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.08em; color: #7d6a57;">Last verified date</div>
          <div>${escapeHtml(verified)}</div>
        </div>
      `;
    },
  },
});

const disabilityLayer = createAmenityLayer({
  rows: disabilityParkingPoints,
  layerId: "disability-parking-layer",
  title: "Disability Parking",
  color: "#3f88c5",
  size: 7,
});

const parkingMeterLayer = createAmenityLayer({
  rows: parkingMeterPoints,
  layerId: "parking-meter-layer",
  title: "Parking Meters",
  color: "#a66b2f",
  size: 6,
});

const rapidTransitLayer = createAmenityLayer({
  rows: rapidTransitPoints,
  layerId: "rapid-transit-layer",
  title: "Rapid Transit",
  color: "#2f8f6b",
  size: 7,
});

// Add amenity layers first, then cafes on top so cafe clicks are easy.
mapElement.map.addMany([disabilityLayer, parkingMeterLayer, rapidTransitLayer, cafeLayer]);
await view.whenLayerView(cafeLayer);

function applySelectedBasemap() {
  const mode = basemapModeSelectEl.value;
  const basemap = BASEMAP_BY_MODE[mode] || BASEMAP_BY_MODE.topographic;
  mapElement.basemap = basemap;
}

function applyAmenityLayerVisibility() {
  const hasAnyAccessibilityFilter =
    disabilityParkingFilterEl.checked || parkingMeterFilterEl.checked || transitAccessFilterEl.checked;

  // If no accessibility checkbox is selected, hide all accessibility point layers.
  if (!hasAnyAccessibilityFilter) {
    disabilityLayer.visible = false;
    parkingMeterLayer.visible = false;
    rapidTransitLayer.visible = false;
    return;
  }

  // If checkboxes are selected, show only matching accessibility point layers.
  disabilityLayer.visible = disabilityParkingFilterEl.checked;
  parkingMeterLayer.visible = parkingMeterFilterEl.checked;
  rapidTransitLayer.visible = transitAccessFilterEl.checked;
}

for (const checkbox of [disabilityParkingFilterEl, parkingMeterFilterEl, transitAccessFilterEl]) {
  checkbox.addEventListener("change", () => {
    applyAmenityLayerVisibility();
  });
}

basemapModeSelectEl.addEventListener("change", applySelectedBasemap);

if (!BASEMAP_BY_MODE[basemapModeSelectEl.value]) {
  basemapModeSelectEl.value = "topographic";
}
applySelectedBasemap();
applyAmenityLayerVisibility();

// Use one deterministic click flow so sidebar details always match the selected cafe.
view.popupEnabled = true;
view.popup.autoOpenEnabled = false;

view.on("click", async (event) => {
  const hit = await view.hitTest(event, { include: [cafeLayer] });
  const cafeGraphic = hit.results.map((result) => result.graphic).find((graphic) => graphic?.attributes?.cafe_id);

  if (cafeGraphic?.attributes?.cafe_id) {
    renderCafeCard(cafeGraphic.attributes);
    view.popup.open({
      features: [cafeGraphic],
      location: event.mapPoint,
    });
    return;
  }

  renderEmptyCafeCard();
  view.popup.close();
});
