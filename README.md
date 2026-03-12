# Vancouver's Best Studies

Beginner-friendly ArcGIS web map project built with:
- Vite
- Vanilla JavaScript
- ArcGIS map components (no React)

## Exact Commands (Mac + Cursor)

```bash
cd "/Users/maggiedi/Desktop/Learning ArcGIS Map"
npm install
python3 -m pip install --user openpyxl
npm run dev
```

Open this URL in your browser:

`http://localhost:5173/`

Note:
- `npm run dev` now auto-runs `scripts/prepare_cafes_for_map.py` first.
- If port 5173 is busy, Vite will use another port (for example 5174).

## API Key Setup

Create (or update) `.env.local` in the project root:

```env
VITE_ARCGIS_API_KEY=YOUR_KEY_HERE
```

Important safety note:
- `.env.local` helps prevent accidental commits when `.gitignore` includes it.
- In a browser app, API keys are still visible to users in network/dev tools.
- So this is not a true secret.
- Use a limited-permission ArcGIS API key.

## What Each File Does

- `index.html`
  - Web page shell with a top title bar, left sidebar, and map panel.
  - Loads `main.js`.
  - Includes stable IDs for JavaScript:
    - `#mapEl`
    - `#selectedCafeCard`
    - `#statusMessage`
    - `#disabilityParkingFilter`
    - `#parkingMeterFilter`
    - `#transitAccessFilter`
    - `#basemapModeSelect`

- `main.js`
  - Reads your API key from `import.meta.env.VITE_ARCGIS_API_KEY`.
  - Sets `esriConfig.apiKey`.
  - Creates the ArcGIS map centered on Vancouver.
  - Loads cafe points from `/data/cafes_map.json`.
  - Loads amenity point layers from:
    - `/data/disability_parking_points.json`
    - `/data/parking_meter_points.json`
    - `/data/rapid_transit_points.json`
  - Uses one combined accessibility control:
    - checked accessibility options control which accessibility point layers are shown
    - cafes are not filtered by these checkboxes
    - if none are checked, cafes still show and accessibility point layers are hidden
  - Switches basemaps from the sidebar selector:
    - topographic
    - satellite
    - hybrid
    - traffic-style (`arcgis/navigation`)
  - Adds clickable cafe points and popup content with:
    - cafe name
    - address
    - last verified date
  - Uses one consistent marker style so all cafe points are the same size.
  - Updates the sidebar card when you click a cafe.
  - Shows clean setup/data error cards if key or data are missing.

- `style.css`
  - Applies the warm color palette:
    - `#8D7B68`
    - `#A4907C`
    - `#C8B6A6`
    - `#F1DEC9`
  - Adds rounded cards, soft shadows, and spacing for a cozy layout.
  - Keeps the map full-size inside the map panel on desktop and mobile.
  - Styles clean message cards for missing key or missing data.

- `scripts/prepare_cafes_for_map.py`
  - Reads `vancouver_cafes_deduped.xlsx` (`cafes_final` sheet).
  - Reads `artifacts/city_base_raw.csv`.
  - Joins by `licence_rsn_or_record_id` -> `licencersn` to get newest `extractdate`.
  - Fetches Vancouver Open Data:
    - `disability-parking`
    - `parking-meters` (`service_status = "In Service"`)
    - `rapid-transit-stations`
    - `business-licences` (for March 2026 open-status classification)
  - Computes nearest-distance accessibility fields for each cafe.
  - Keeps only cafes classified as open as of March 2026 policy.
  - Applies a second coffee-only suitability filter to remove restaurant-only or non-cafe rows.
  - Writes review CSV for removed rows:
    - `artifacts/cafes_removed_or_uncertain_march_2026.csv`
    - `artifacts/cafes_removed_non_coffee_march_2026.csv`
  - Caches Open Data responses in:
    - `artifacts/open_data_disability_parking.json`
    - `artifacts/open_data_parking_meters.json`
    - `artifacts/open_data_rapid_transit_stations.json`
    - `artifacts/open_data_business_licences_snapshot.json`
  - Writes:
    - `public/data/cafes_map.json`
    - `public/data/disability_parking_points.json`
    - `public/data/parking_meter_points.json`
    - `public/data/rapid_transit_points.json`

- `public/data/cafes_map.json` (generated file)
  - Final map-ready data used by the app.
  - Fields:
    - `cafe_id`
    - `display_name`
    - `street_address`
    - `latitude`
    - `longitude`
    - `outlet_score` (proxy from `source_count`)
    - `last_verified_date`
    - `has_disability_parking_nearby`
    - `has_parking_meter_nearby`
    - `has_rapid_transit_nearby`
    - `nearest_disability_parking_m`
    - `nearest_parking_meter_m`
    - `nearest_rapid_transit_m`
    - `open_status`
    - `open_status_extractdate`

- `.env.local`
  - Local-only ArcGIS API key file.
  - Should never be hardcoded into JavaScript.

## UI Polish Notes

- The layout now feels like a cafe guide:
  - top title/description
  - left info sidebar
  - large map panel
- Accessibility point layers now use Vancouver Open Data.
- Amenity point layers are controlled by the three filter checkboxes.
- Basemap modes are selectable from the sidebar.
- Popups and sidebar details are short and easy to scan.

## March 2026 Open-Status Policy

Source:
- City of Vancouver `business-licences` dataset snapshot through `2026-03-31`

Status mapping:
- `Issued` -> kept as open
- `Gone Out of Business`, `Inactive`, `Cancelled` -> removed
- `Pending`, mixed/conflicting, or no confident match -> removed as uncertain

Match order:
1. `licence_rsn_or_record_id` -> `licencersn`
2. exact normalized `display_name + street_address` fallback

## Coffee-Only Filtering Policy

After open-status filtering, rows are checked with this rule order:
1. Keep if any curated coffee source flag is `1` (`source_matador`, `source_vandira`, `source_vancouver_coffee_snob`, `source_yelp`).
2. Keep if `display_name` or `businesstradename` or `matched_source_names` contains coffee/drink/pastry keywords.
3. Remove if `business_type_city` is in hard non-cafe business types.
4. Keep by legal-name fallback only when:
   - `businessname` contains coffee/drink/pastry keywords,
   - `business_type_city` is in allowed fallback types,
   - and `display_name` + `businesstradename` do not contain restaurant-only terms.
5. Otherwise remove as `no_coffee_signal`.

Include keywords:
- `coffee, cafe, café, espresso, latte, mocha, tea, chai, bubble, boba, bakery, pastry, pastries, cake, dessert, donut, doughnut, gelato, ice cream, smoothie, juice, roast, roastery, patisserie, waffle, crepe, confection`

Restaurant-only keywords:
- `restaurant, restro, bar, sushi, ramen, pho, shawarma, oyster, seafood, pizzeria, pizza, pub, tavern, kitchen, grill, bbq, butcher, steak, noodle, burger, donair, wings, bistro`

Hard non-cafe business types:
- `Caterer, Street Vendor, Liquor Establishment, Hall / Spectator Sports Venue, Business Support Services, Association or Society, Entertainment Facility, Beauty Services, Consulting and Management Services, Liquor License Application, Temp Liquor Licence Amendment, Retail Dealer - Used Goods, Wholesale Dealer - Non-Food, General Repair and Maintenance, Wholesale Dealer - Food, Non-Food Manufacturer Assembler and Processor, Food Manufacturer Assembler and Processor, Manufacturer - Food *Historic*, Food Market`

Allowed legal-fallback types:
- `Restaurant, Restaurant Class 1 *Historic*, Limited Service Food Establishment, Ltd Service Food Establishment *Historic*, Retail Dealer - Food, Retail Dealer - Food *Historic*, Retail Dealer`

## Vancouver Open Data Sources

- `disability-parking`
- `parking-meters` (in-service only)
- `rapid-transit-stations`

## Accessibility Thresholds

- Disability parking nearby: `<= 250m`
- Parking meter nearby: `<= 200m`
- Rapid transit nearby: `<= 600m`

These are distance-based proximity checks from each cafe point.

## Basemap Modes

- `Topographic` -> `topo-vector`
- `Satellite` -> `satellite`
- `Hybrid` -> `hybrid`
- `Traffic-style` -> `arcgis/navigation`

Note: Traffic-style mode is a navigation basemap style, not live traffic speed overlays.

## Beginner Testing Checklist

1. Run data prep:
   - `python3 scripts/prepare_cafes_for_map.py`
2. Confirm this file exists:
   - `public/data/cafes_map.json`
3. Start app:
   - `npm run dev`
4. Open:
   - `http://localhost:5173/`
5. You should see:
   - full-page Vancouver basemap
   - open cafes only (March 2026 policy)
   - all cafe points use the same marker size
   - one combined accessibility control section in the sidebar
   - basemap selector in the sidebar
6. Click a cafe point:
   - popup shows cafe name, address, and last verified date
7. Test accessibility checkboxes:
   - check one option and its point layer appears
   - uncheck all options and only cafes remain on the map
8. Test basemap mode:
   - switch between topographic/satellite/hybrid/traffic-style
9. Check removed/uncertain rows:
   - open `artifacts/cafes_removed_or_uncertain_march_2026.csv`
   - open `artifacts/cafes_removed_non_coffee_march_2026.csv`

## Common Beginner Mistakes

- Forgot to run the data prep script before `npm run dev`.
- Used wrong env variable name (must be `VITE_ARCGIS_API_KEY`).
- Changed `.env.local` but did not restart Vite.
- Opened the wrong URL/port.
- Put API key directly in `main.js` (do not do this).
- Expecting transit to include all bus stops (this version uses rapid transit stations).
- Network issue during Open Data fetch with no cache available yet.
- Not noticing amenity points because the layer toggle is off.
- Looking for a removed cafe that is in the March 2026 review CSV.

## Open Data Troubleshooting

- If Open Data fetch fails temporarily, rerun:
  - `python3 scripts/prepare_cafes_for_map.py`
- If SSL certificate validation fails locally, the script retries with unverified SSL and prints a warning.
- If the network is down and cache files exist, the script uses cache automatically.
- If the network is down and no cache exists yet, run again when online once to create cache files.
- If your cafe list looks too short, review:
  - `artifacts/cafes_removed_or_uncertain_march_2026.csv`
  - `artifacts/cafes_removed_non_coffee_march_2026.csv`
- If a known cafe was removed by the coffee-only filter, adjust keyword/type lists in `scripts/prepare_cafes_for_map.py` and rerun.

## ArcGIS API Key Privileges You Need

Required:
- Basemap access for ArcGIS web map display.

Not needed for this project:
- Geocoding
- Routing
- Elevation
- Advanced analysis services

Recommended restrictions:
- Restrict by HTTP referrer for local dev and your future deploy domain.
- Example local referrer: `http://localhost:5173/*`
