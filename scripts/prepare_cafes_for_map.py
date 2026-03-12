#!/usr/bin/env python3
"""Create map-ready JSON files from cafe workbook + Vancouver Open Data."""

from __future__ import annotations

import csv
import json
import math
import re
import ssl
from collections import Counter
from datetime import UTC, date, datetime
from pathlib import Path
from urllib import error, parse, request

try:
    from openpyxl import load_workbook
except ModuleNotFoundError:
    print("Missing dependency: openpyxl")
    print("Install it with: python3 -m pip install --user openpyxl")
    raise SystemExit(1)


ROOT = Path(__file__).resolve().parents[1]
INPUT_WORKBOOK = ROOT / "vancouver_cafes_deduped.xlsx"
INPUT_CITY_CSV = ROOT / "artifacts" / "city_base_raw.csv"
ARTIFACTS_DIR = ROOT / "artifacts"

OUTPUT_CAFES_JSON = ROOT / "public" / "data" / "cafes_map.json"
OUTPUT_DISABILITY_POINTS_JSON = ROOT / "public" / "data" / "disability_parking_points.json"
OUTPUT_PARKING_METER_POINTS_JSON = ROOT / "public" / "data" / "parking_meter_points.json"
OUTPUT_RAPID_TRANSIT_POINTS_JSON = ROOT / "public" / "data" / "rapid_transit_points.json"
OUTPUT_REVIEW_CSV = ARTIFACTS_DIR / "cafes_removed_or_uncertain_march_2026.csv"
OUTPUT_NON_COFFEE_REVIEW_CSV = ARTIFACTS_DIR / "cafes_removed_non_coffee_march_2026.csv"

OPEN_DATA_BASE_URL = "https://opendata.vancouver.ca/api/explore/v2.1/catalog/datasets"
OPEN_DATA_LIMIT = 100
MARCH_2026_CUTOFF = date(2026, 3, 31)

DISTANCE_THRESHOLD_DISABILITY_M = 250
DISTANCE_THRESHOLD_PARKING_METER_M = 200
DISTANCE_THRESHOLD_RAPID_TRANSIT_M = 600

DISABILITY_PARKING_CACHE = ARTIFACTS_DIR / "open_data_disability_parking.json"
PARKING_METERS_CACHE = ARTIFACTS_DIR / "open_data_parking_meters.json"
RAPID_TRANSIT_CACHE = ARTIFACTS_DIR / "open_data_rapid_transit_stations.json"
BUSINESS_LICENCES_CACHE = ARTIFACTS_DIR / "open_data_business_licences_snapshot.json"

BUSINESS_LICENCE_ID_CHUNK_SIZE = 80
BUSINESS_LICENCE_NAME_CHUNK_SIZE = 20
BUSINESS_LICENCES_SNAPSHOT_SELECT = (
    "licencersn,businessname,businesstradename,unit,unittype,house,street,postalcode,status,extractdate,city"
)

STATUS_OPEN = {"Issued"}
STATUS_CLOSED = {"Gone Out of Business", "Inactive", "Cancelled"}
STATUS_UNCERTAIN = {"Pending"}

INCLUDE_KEYWORDS = [
    "coffee",
    "cafe",
    "café",
    "espresso",
    "latte",
    "mocha",
    "tea",
    "chai",
    "bubble",
    "boba",
    "bakery",
    "pastry",
    "pastries",
    "cake",
    "dessert",
    "donut",
    "doughnut",
    "gelato",
    "ice cream",
    "smoothie",
    "juice",
    "roast",
    "roastery",
    "patisserie",
    "waffle",
    "crepe",
    "confection",
]

RESTAURANT_KEYWORDS = [
    "restaurant",
    "restro",
    "bar",
    "sushi",
    "ramen",
    "pho",
    "shawarma",
    "oyster",
    "seafood",
    "pizzeria",
    "pizza",
    "pub",
    "tavern",
    "kitchen",
    "grill",
    "bbq",
    "butcher",
    "steak",
    "noodle",
    "burger",
    "donair",
    "wings",
    "bistro",
]

HARD_NON_CAFE_TYPES = {
    "Caterer",
    "Street Vendor",
    "Liquor Establishment",
    "Hall / Spectator Sports Venue",
    "Business Support Services",
    "Association or Society",
    "Entertainment Facility",
    "Beauty Services",
    "Consulting and Management Services",
    "Liquor License Application",
    "Temp Liquor Licence Amendment",
    "Retail Dealer - Used Goods",
    "Wholesale Dealer - Non-Food",
    "General Repair and Maintenance",
    "Wholesale Dealer - Food",
    "Non-Food Manufacturer Assembler and Processor",
    "Food Manufacturer Assembler and Processor",
    "Manufacturer - Food *Historic*",
    "Food Market",
}

ALLOWED_LEGAL_FALLBACK_TYPES = {
    "Restaurant",
    "Restaurant Class 1 *Historic*",
    "Limited Service Food Establishment",
    "Ltd Service Food Establishment *Historic*",
    "Retail Dealer - Food",
    "Retail Dealer - Food *Historic*",
    "Retail Dealer",
}

CURATED_SOURCE_FIELDS = [
    "source_matador",
    "source_vandira",
    "source_vancouver_coffee_snob",
    "source_yelp",
]


def parse_datetime(value: str | None) -> datetime | None:
    """Parse ISO-like datetime values safely."""
    if not value:
        return None
    text = str(value).strip()
    if not text:
        return None
    try:
        parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            return parsed.replace(tzinfo=UTC)
        return parsed
    except ValueError:
        pass

    try:
        parsed = datetime.fromisoformat(text[:10])
        if parsed.tzinfo is None:
            return parsed.replace(tzinfo=UTC)
        return parsed
    except ValueError:
        return None


def parse_float(value) -> float | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_int(value) -> int:
    if value is None:
        return 0
    text = str(value).strip()
    if not text:
        return 0
    try:
        return int(float(text))
    except ValueError:
        return 0


def parse_binary_flag(value) -> int:
    text = str(value or "").strip().lower()
    if text in {"1", "true", "yes"}:
        return 1
    return 0


def split_licence_ids(value: str | None) -> list[str]:
    if not value:
        return []
    raw = str(value).strip()
    if not raw:
        return []
    parts = re.split(r"[;,|]+", raw)
    return [part.strip() for part in parts if part.strip()]


def chunked(values: list[str], size: int) -> list[list[str]]:
    if size <= 0:
        return [values]
    return [values[index : index + size] for index in range(0, len(values), size)]


def ods_quote(value: str) -> str:
    """Quote a value safely for Opendatasoft SQL-like where expressions."""
    escaped = value.replace("\\", "\\\\").replace('"', '\\"')
    return f'"{escaped}"'


def normalize_name(value: str | None) -> str:
    text = (value or "").strip().lower()
    if not text:
        return ""
    text = text.replace("&", " and ")
    text = re.sub(r"[’'`]+", "", text)
    text = re.sub(r"[^a-z0-9 ]+", " ", text)
    return " ".join(text.split())


def normalize_address(value: str | None) -> str:
    text = (value or "").strip().upper()
    if not text:
        return ""

    text = text.replace(" AVENUE", " AVE")
    text = text.replace(" STREET", " ST")
    text = text.replace(" ROAD", " RD")
    text = text.replace(" DRIVE", " DR")
    text = text.replace(" BOULEVARD", " BLVD")
    text = text.replace(" PLACE", " PL")
    text = text.replace(" COURT", " CT")

    text = re.sub(r"[^A-Z0-9 ]+", " ", text)
    return " ".join(text.split())


def newest_extractdate_by_rsn(city_csv_path: Path) -> dict[str, datetime]:
    newest: dict[str, datetime] = {}
    with city_csv_path.open("r", encoding="utf-8", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            rsn = (row.get("licencersn") or "").strip()
            if not rsn:
                continue
            extract_dt = parse_datetime(row.get("extractdate"))
            if extract_dt is None:
                continue
            current = newest.get(rsn)
            if current is None or extract_dt > current:
                newest[rsn] = extract_dt
    return newest


def newest_city_row_by_rsn(city_csv_path: Path) -> dict[str, dict]:
    newest_rows: dict[str, dict] = {}
    newest_dates: dict[str, datetime] = {}

    with city_csv_path.open("r", encoding="utf-8", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            rsn = (row.get("licencersn") or "").strip()
            if not rsn:
                continue
            extract_dt = parse_datetime(row.get("extractdate"))
            if extract_dt is None:
                continue

            current_dt = newest_dates.get(rsn)
            if current_dt is None or extract_dt > current_dt:
                newest_dates[rsn] = extract_dt
                newest_rows[rsn] = row

    return newest_rows


def parse_geo_point(value) -> tuple[float, float] | None:
    """Extract (lat, lon) from a City Open Data geo_point_2d object."""
    if not isinstance(value, dict):
        return None
    lat = parse_float(value.get("lat"))
    lon = parse_float(value.get("lon"))
    if lat is None or lon is None:
        return None
    return lat, lon


def haversine_distance_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Return distance in meters between two WGS84 points."""
    earth_radius_m = 6_371_000
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)
    delta_phi = math.radians(lat2 - lat1)
    delta_lambda = math.radians(lon2 - lon1)

    a = math.sin(delta_phi / 2) ** 2 + math.cos(phi1) * math.cos(phi2) * math.sin(delta_lambda / 2) ** 2
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    return earth_radius_m * c


def nearest_distance_m(lat: float, lon: float, points: list[tuple[float, float]]) -> float | None:
    if not points:
        return None
    nearest = min(haversine_distance_m(lat, lon, pt_lat, pt_lon) for pt_lat, pt_lon in points)
    return round(nearest, 1)


def should_retry_with_unverified_ssl(exc: Exception) -> bool:
    if isinstance(exc, ssl.SSLCertVerificationError):
        return True
    if isinstance(exc, error.URLError):
        reason = exc.reason
        if isinstance(reason, ssl.SSLCertVerificationError):
            return True
        if "CERTIFICATE_VERIFY_FAILED" in str(reason):
            return True
    return False


def read_cache_records(cache_path: Path) -> list[dict]:
    with cache_path.open("r", encoding="utf-8") as handle:
        cached = json.load(handle)
    if isinstance(cached, list):
        return [row for row in cached if isinstance(row, dict)]
    records = cached.get("records", [])
    return [row for row in records if isinstance(row, dict)]


def write_cache_records(cache_path: Path, dataset_id: str, where: str | None, records: list[dict]) -> None:
    payload = {
        "dataset_id": dataset_id,
        "where": where,
        "fetched_at": datetime.now(UTC).isoformat(timespec="seconds").replace("+00:00", "Z"),
        "record_count": len(records),
        "records": records,
    }
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    with cache_path.open("w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)


def _fetch_dataset_records_network(
    dataset_id: str,
    where: str | None = None,
    context: ssl.SSLContext | None = None,
    select: str | None = None,
) -> list[dict]:
    records: list[dict] = []
    offset = 0

    while True:
        query = {"limit": str(OPEN_DATA_LIMIT), "offset": str(offset)}
        if where:
            query["where"] = where
        if select:
            query["select"] = select
        query_string = parse.urlencode(query)
        url = f"{OPEN_DATA_BASE_URL}/{dataset_id}/records?{query_string}"

        payload = None
        last_page_error: Exception | None = None
        for _attempt in range(3):
            try:
                with request.urlopen(url, timeout=30, context=context) as response:
                    payload = json.load(response)
                last_page_error = None
                break
            except Exception as exc:
                last_page_error = exc
        if payload is None and last_page_error is not None:
            raise last_page_error

        page_rows = payload.get("results", [])
        if not isinstance(page_rows, list):
            raise RuntimeError(f"Unexpected response shape from dataset '{dataset_id}'.")

        records.extend(row for row in page_rows if isinstance(row, dict))

        if len(page_rows) < OPEN_DATA_LIMIT:
            break

        offset += OPEN_DATA_LIMIT
        total_count = payload.get("total_count")
        if isinstance(total_count, int) and offset >= total_count:
            break

    return records


def fetch_dataset_records(
    dataset_id: str, cache_path: Path, where: str | None = None, select: str | None = None
) -> tuple[list[dict], str]:
    """
    Fetch records from Vancouver Open Data with cache fallback.

    Returns:
        records, source ("network" or "cache")
    """
    try:
        records = _fetch_dataset_records_network(dataset_id=dataset_id, where=where, select=select)
        write_cache_records(cache_path=cache_path, dataset_id=dataset_id, where=where, records=records)
        return records, "network"
    except Exception as first_error:
        if should_retry_with_unverified_ssl(first_error):
            print(
                f"Warning: SSL verification failed for '{dataset_id}'. "
                "Retrying with unverified SSL context."
            )
            insecure_context = ssl._create_unverified_context()
            try:
                records = _fetch_dataset_records_network(
                    dataset_id=dataset_id, where=where, context=insecure_context, select=select
                )
                write_cache_records(cache_path=cache_path, dataset_id=dataset_id, where=where, records=records)
                return records, "network"
            except Exception as retry_error:
                first_error = retry_error

        if cache_path.exists():
            print(
                f"Warning: Could not fetch '{dataset_id}' from network ({first_error}). "
                f"Using cached data: {cache_path}"
            )
            return read_cache_records(cache_path), "cache"

        raise RuntimeError(
            f"Could not fetch dataset '{dataset_id}' and no cache file exists at {cache_path}. "
            f"Last error: {first_error}"
        ) from first_error


def dedupe_business_rows(rows: list[dict]) -> list[dict]:
    seen: set[tuple] = set()
    deduped: list[dict] = []

    for row in rows:
        key = (
            str(row.get("licencersn") or "").strip(),
            str(row.get("extractdate") or "").strip(),
            str(row.get("status") or "").strip(),
            str(row.get("businessname") or "").strip(),
            str(row.get("businesstradename") or "").strip(),
            str(row.get("unit") or "").strip(),
            str(row.get("unittype") or "").strip(),
            str(row.get("house") or "").strip(),
            str(row.get("street") or "").strip(),
            str(row.get("postalcode") or "").strip(),
        )
        if key in seen:
            continue
        seen.add(key)
        deduped.append(row)

    return deduped


def fetch_business_rows_by_licence_ids(licence_ids: list[str], context: ssl.SSLContext | None) -> list[dict]:
    records: list[dict] = []
    for id_chunk in chunked(licence_ids, BUSINESS_LICENCE_ID_CHUNK_SIZE):
        if not id_chunk:
            continue
        quoted_ids = ",".join(ods_quote(value) for value in id_chunk)
        where = f'city="Vancouver" AND licencersn in ({quoted_ids})'
        chunk_rows = _fetch_dataset_records_network(
            dataset_id="business-licences",
            where=where,
            context=context,
            select=BUSINESS_LICENCES_SNAPSHOT_SELECT,
        )
        records.extend(chunk_rows)
    return records


def fetch_business_rows_by_display_names(display_names: list[str], context: ssl.SSLContext | None) -> list[dict]:
    records: list[dict] = []
    for name_chunk in chunked(display_names, BUSINESS_LICENCE_NAME_CHUNK_SIZE):
        if not name_chunk:
            continue
        quoted_names = ",".join(ods_quote(value) for value in name_chunk)
        where = (
            'city="Vancouver" AND '
            f"(businessname in ({quoted_names}) OR businesstradename in ({quoted_names}))"
        )
        chunk_rows = _fetch_dataset_records_network(
            dataset_id="business-licences",
            where=where,
            context=context,
            select=BUSINESS_LICENCES_SNAPSHOT_SELECT,
        )
        records.extend(chunk_rows)
    return records


def fetch_business_snapshot_rows(cafe_rows: list[dict]) -> tuple[list[dict], str]:
    unique_licence_ids = sorted(
        {
            licence_id
            for row in cafe_rows
            for licence_id in row.get("licence_ids", [])
            if licence_id
        }
    )

    def fetch_with_context(context: ssl.SSLContext | None) -> list[dict]:
        records_from_ids = fetch_business_rows_by_licence_ids(unique_licence_ids, context)
        snapshot_by_rsn, _ = build_business_snapshot_index(records_from_ids)

        # Only run fallback name lookup for rows that did not match any licence ID.
        fallback_names = sorted(
            {
                row["display_name"]
                for row in cafe_rows
                if row.get("display_name")
                and (
                    not row.get("licence_ids")
                    or not any(licence_id in snapshot_by_rsn for licence_id in row["licence_ids"])
                )
            }
        )
        records_from_names = fetch_business_rows_by_display_names(fallback_names, context)
        return dedupe_business_rows(records_from_ids + records_from_names)

    try:
        records = fetch_with_context(context=None)
        write_cache_records(
            cache_path=BUSINESS_LICENCES_CACHE,
            dataset_id="business-licences",
            where="chunked_by_licence_ids_and_display_name",
            records=records,
        )
        return records, "network"
    except Exception as first_error:
        if should_retry_with_unverified_ssl(first_error):
            print(
                "Warning: SSL verification failed for 'business-licences'. "
                "Retrying with unverified SSL context."
            )
            insecure_context = ssl._create_unverified_context()
            try:
                records = fetch_with_context(context=insecure_context)
                write_cache_records(
                    cache_path=BUSINESS_LICENCES_CACHE,
                    dataset_id="business-licences",
                    where="chunked_by_licence_ids_and_display_name",
                    records=records,
                )
                return records, "network"
            except Exception as retry_error:
                first_error = retry_error

        if BUSINESS_LICENCES_CACHE.exists():
            print(
                f"Warning: Could not fetch 'business-licences' from network ({first_error}). "
                f"Using cached data: {BUSINESS_LICENCES_CACHE}"
            )
            return read_cache_records(BUSINESS_LICENCES_CACHE), "cache"

        raise RuntimeError(
            "Could not fetch business licence status data and no cache file exists at "
            f"{BUSINESS_LICENCES_CACHE}. Last error: {first_error}"
        ) from first_error


def extract_points(rows: list[dict], key: str = "geo_point_2d") -> list[tuple[float, float]]:
    points: list[tuple[float, float]] = []
    for row in rows:
        point = parse_geo_point(row.get(key))
        if point is None:
            continue
        points.append(point)
    return points


def build_street_address_from_licence_row(row: dict) -> str:
    unit = str(row.get("unit") or "").strip()
    unittype = str(row.get("unittype") or "").strip()
    house = str(row.get("house") or "").strip()
    street = str(row.get("street") or "").strip()

    unit_part = ""
    if unit:
        unit_part = f"{unittype} {unit}".strip() if unittype else f"Unit {unit}"

    parts = [part for part in [unit_part, house, street] if part]
    return " ".join(parts).strip()


def classify_statuses(statuses: list[str]) -> str:
    unique_statuses = {status for status in statuses if status}
    if not unique_statuses:
        return "uncertain"
    if unique_statuses <= STATUS_OPEN:
        return "open"
    if unique_statuses <= STATUS_CLOSED:
        return "closed"
    if unique_statuses <= STATUS_UNCERTAIN:
        return "uncertain"
    return "uncertain"


def status_evidence(rows: list[dict]) -> str:
    parts = []
    for row in rows:
        rsn = str(row.get("licencersn") or "")
        status = str(row.get("status") or "")
        extractdate = str(row.get("extractdate") or "")
        parts.append(f"{rsn}:{status}@{extractdate}")
    return " | ".join(parts)


def build_business_snapshot_index(rows: list[dict]) -> tuple[dict[str, dict], dict[tuple[str, str], list[dict]]]:
    latest_by_rsn: dict[str, dict] = {}

    for row in rows:
        rsn = str(row.get("licencersn") or "").strip()
        if not rsn:
            continue
        extract_dt = parse_datetime(row.get("extractdate"))
        if extract_dt is None:
            continue
        if extract_dt.date() > MARCH_2026_CUTOFF:
            continue

        current = latest_by_rsn.get(rsn)
        if current is None:
            latest_by_rsn[rsn] = row
            continue

        current_dt = parse_datetime(current.get("extractdate"))
        if current_dt is None or extract_dt > current_dt:
            latest_by_rsn[rsn] = row

    by_name_address: dict[tuple[str, str], list[dict]] = {}
    for row in latest_by_rsn.values():
        display_name = str(row.get("businesstradename") or row.get("businessname") or "").strip()
        street_address = build_street_address_from_licence_row(row)

        normalized_name = normalize_name(display_name)
        normalized_address = normalize_address(street_address)
        if not normalized_name or not normalized_address:
            continue

        key = (normalized_name, normalized_address)
        by_name_address.setdefault(key, []).append(row)

    return latest_by_rsn, by_name_address


def contains_any_keyword(text: str, keywords: list[str]) -> tuple[bool, list[str]]:
    lowered = text.lower()
    matched = [keyword for keyword in keywords if keyword in lowered]
    return len(matched) > 0, matched


def classify_coffee_suitability(
    source_row: dict,
    snapshot_by_rsn: dict[str, dict],
    city_latest_by_rsn: dict[str, dict],
) -> tuple[bool, str, str]:
    """
    Decide if a row is coffee-suitable using the balanced map-only policy.

    Returns:
        keep_row, reason, matched_signals
    """
    licence_ids = source_row.get("licence_ids", [])
    linked_city_rows = [city_latest_by_rsn[rsn] for rsn in licence_ids if rsn in city_latest_by_rsn]
    if linked_city_rows:
        linked_rows = linked_city_rows
    else:
        linked_rows = [snapshot_by_rsn[rsn] for rsn in licence_ids if rsn in snapshot_by_rsn]

    display_name = str(source_row.get("display_name") or "")
    matched_source_names = str(source_row.get("matched_source_names") or "")
    business_type_city = str(source_row.get("business_type_city") or "")
    legal_names = " ".join(str(row.get("businessname") or "") for row in linked_rows)
    trade_names = " ".join(str(row.get("businesstradename") or "") for row in linked_rows)

    source_hits = [field for field in CURATED_SOURCE_FIELDS if parse_binary_flag(source_row.get(field)) == 1]
    if source_hits:
        return True, "curated_source", f"curated_source={','.join(source_hits)}"

    primary_text = " ".join([display_name, trade_names, matched_source_names])
    primary_hit, primary_keywords = contains_any_keyword(primary_text, INCLUDE_KEYWORDS)
    if primary_hit:
        return True, "primary_keyword", f"primary_keywords={','.join(primary_keywords)}"

    if business_type_city in HARD_NON_CAFE_TYPES:
        return False, "hard_non_cafe_type", f"business_type_city={business_type_city}"

    legal_hit, legal_keywords = contains_any_keyword(legal_names, INCLUDE_KEYWORDS)
    rest_hit, rest_keywords = contains_any_keyword(" ".join([display_name, trade_names]), RESTAURANT_KEYWORDS)

    if legal_hit and business_type_city in ALLOWED_LEGAL_FALLBACK_TYPES and not rest_hit:
        return (
            True,
            "legal_name_fallback",
            f"legal_keywords={','.join(legal_keywords)};business_type_city={business_type_city}",
        )

    signal_parts = [
        f"business_type_city={business_type_city}",
        f"legal_has_include={int(legal_hit)}",
        f"rest_term_in_display_or_trade={int(rest_hit)}",
    ]
    if legal_hit:
        signal_parts.append(f"legal_keywords={','.join(legal_keywords)}")
    if rest_hit:
        signal_parts.append(f"restaurant_keywords={','.join(rest_keywords)}")

    return False, "no_coffee_signal", ";".join(signal_parts)


def build_amenity_points(rows: list[dict], prefix: str, label_keys: list[str]) -> list[dict]:
    output: list[dict] = []
    for idx, row in enumerate(rows, start=1):
        point = parse_geo_point(row.get("geo_point_2d"))
        if point is None:
            continue

        latitude, longitude = point
        name_or_label = ""
        for key in label_keys:
            value = str(row.get(key) or "").strip()
            if value:
                name_or_label = value
                break

        item_id = str(row.get("meter_id") or row.get("station") or row.get("location") or "").strip()
        if not item_id:
            item_id = f"{prefix}_{idx}"

        output.append(
            {
                "id": item_id,
                "name_or_label": name_or_label,
                "latitude": latitude,
                "longitude": longitude,
            }
        )

    return output


def write_json(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as handle:
        json.dump(rows, handle, ensure_ascii=False, indent=2)


def write_review_csv(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "cafe_id",
                "display_name",
                "street_address",
                "classification",
                "status_evidence",
                "match_method",
                "notes",
            ],
        )
        writer.writeheader()
        writer.writerows(rows)


def write_non_coffee_review_csv(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "cafe_id",
                "display_name",
                "street_address",
                "business_type_city",
                "remove_reason",
                "matched_signals",
                "source_flags",
                "licence_rsn_or_record_id",
                "notes",
            ],
        )
        writer.writeheader()
        writer.writerows(rows)


def resolve_open_status(
    display_name: str,
    street_address: str,
    licence_ids: list[str],
    snapshot_by_rsn: dict[str, dict],
    snapshot_by_name_address: dict[tuple[str, str], list[dict]],
) -> tuple[str, str, str, str]:
    """
    Determine open/closed/uncertain using primary licence IDs then exact name+address fallback.

    Returns:
        classification, match_method, status_evidence, latest_extractdate_iso
    """
    matched_by_id = [snapshot_by_rsn[rsn] for rsn in licence_ids if rsn in snapshot_by_rsn]
    if matched_by_id:
        statuses = [str(row.get("status") or "").strip() for row in matched_by_id]
        classification = classify_statuses(statuses)
        latest_dt = None
        for row in matched_by_id:
            dt = parse_datetime(row.get("extractdate"))
            if dt is None:
                continue
            if latest_dt is None or dt > latest_dt:
                latest_dt = dt
        latest_extract = latest_dt.date().isoformat() if latest_dt else ""
        return classification, "licence_rsn", status_evidence(matched_by_id), latest_extract

    normalized_name = normalize_name(display_name)
    normalized_address = normalize_address(street_address)
    fallback_matches = snapshot_by_name_address.get((normalized_name, normalized_address), [])
    if fallback_matches:
        statuses = [str(row.get("status") or "").strip() for row in fallback_matches]
        classification = classify_statuses(statuses)
        latest_dt = None
        for row in fallback_matches:
            dt = parse_datetime(row.get("extractdate"))
            if dt is None:
                continue
            if latest_dt is None or dt > latest_dt:
                latest_dt = dt
        latest_extract = latest_dt.date().isoformat() if latest_dt else ""
        return classification, "name_address_exact", status_evidence(fallback_matches), latest_extract

    return "uncertain", "none", "No March 2026 status match in business-licences snapshot", ""


def main() -> int:
    if not INPUT_WORKBOOK.exists():
        print(f"Input workbook not found: {INPUT_WORKBOOK}")
        return 1
    if not INPUT_CITY_CSV.exists():
        print(f"Input CSV not found: {INPUT_CITY_CSV}")
        return 1

    workbook = load_workbook(INPUT_WORKBOOK, data_only=True)
    if "cafes_final" not in workbook.sheetnames:
        print('The workbook is missing a "cafes_final" sheet.')
        return 1

    sheet = workbook["cafes_final"]
    headers = [cell.value for cell in sheet[1]]
    header_index = {name: idx for idx, name in enumerate(headers)}

    required_columns = [
        "cafe_id",
        "display_name",
        "street_address",
        "latitude",
        "longitude",
        "business_type_city",
        "source_count",
        "source_yelp",
        "source_matador",
        "source_vandira",
        "source_vancouver_coffee_snob",
        "matched_source_names",
        "licence_rsn_or_record_id",
    ]
    missing = [col for col in required_columns if col not in header_index]
    if missing:
        print(f"Missing required columns in cafes_final: {missing}")
        return 1

    cafe_source_rows: list[dict] = []
    for source_row in sheet.iter_rows(min_row=2, values_only=True):
        cafe_source_rows.append(
            {
                "cafe_id": str(source_row[header_index["cafe_id"]] or "").strip(),
                "display_name": str(source_row[header_index["display_name"]] or "").strip(),
                "street_address": str(source_row[header_index["street_address"]] or "").strip(),
                "latitude_raw": source_row[header_index["latitude"]],
                "longitude_raw": source_row[header_index["longitude"]],
                "business_type_city": str(source_row[header_index["business_type_city"]] or "").strip(),
                "source_count_raw": source_row[header_index["source_count"]],
                "source_yelp": source_row[header_index["source_yelp"]],
                "source_matador": source_row[header_index["source_matador"]],
                "source_vandira": source_row[header_index["source_vandira"]],
                "source_vancouver_coffee_snob": source_row[header_index["source_vancouver_coffee_snob"]],
                "matched_source_names": str(source_row[header_index["matched_source_names"]] or "").strip(),
                "licence_rsn_or_record_id_raw": str(source_row[header_index["licence_rsn_or_record_id"]] or "").strip(),
                "licence_ids": split_licence_ids(source_row[header_index["licence_rsn_or_record_id"]]),
            }
        )

    extractdate_lookup = newest_extractdate_by_rsn(INPUT_CITY_CSV)
    city_latest_by_rsn = newest_city_row_by_rsn(INPUT_CITY_CSV)

    try:
        disability_records, disability_source = fetch_dataset_records(
            dataset_id="disability-parking",
            cache_path=DISABILITY_PARKING_CACHE,
        )
        parking_meter_records, parking_meter_source = fetch_dataset_records(
            dataset_id="parking-meters",
            cache_path=PARKING_METERS_CACHE,
            where='service_status = "In Service"',
        )
        rapid_transit_records, rapid_transit_source = fetch_dataset_records(
            dataset_id="rapid-transit-stations",
            cache_path=RAPID_TRANSIT_CACHE,
        )
        business_licence_rows, business_licence_source = fetch_business_snapshot_rows(cafe_source_rows)
    except RuntimeError as exc:
        print(str(exc))
        return 1

    disability_points = extract_points(disability_records)
    parking_meter_points = extract_points(parking_meter_records)
    rapid_transit_points = extract_points(rapid_transit_records)

    disability_points_for_map = build_amenity_points(
        rows=disability_records,
        prefix="disability",
        label_keys=["location", "description", "notes"],
    )
    parking_meter_points_for_map = build_amenity_points(
        rows=parking_meter_records,
        prefix="meter",
        label_keys=["meter_id", "direction", "sector"],
    )
    rapid_transit_points_for_map = build_amenity_points(
        rows=rapid_transit_records,
        prefix="transit",
        label_keys=["station", "geo_local_area"],
    )

    snapshot_by_rsn, snapshot_by_name_address = build_business_snapshot_index(business_licence_rows)

    rows_read = len(cafe_source_rows)
    rows_open_before_coffee_filter = 0
    rows_removed_by_coffee_filter = 0
    rows_kept_after_coffee_filter = 0
    rows_written_to_map = 0
    rows_removed_closed = 0
    rows_removed_uncertain = 0
    rows_skipped_no_coords = 0
    rows_missing_verified_date = 0
    rows_with_disability_parking = 0
    rows_with_parking_meter = 0
    rows_with_rapid_transit = 0
    coffee_filter_remove_reasons: Counter[str] = Counter()

    cafes_output_rows: list[dict] = []
    review_rows: list[dict] = []
    non_coffee_review_rows: list[dict] = []

    for source_row in cafe_source_rows:
        display_name = source_row["display_name"]
        street_address = source_row["street_address"]
        licence_ids = source_row["licence_ids"]

        classification, match_method, evidence, open_status_extractdate = resolve_open_status(
            display_name=display_name,
            street_address=street_address,
            licence_ids=licence_ids,
            snapshot_by_rsn=snapshot_by_rsn,
            snapshot_by_name_address=snapshot_by_name_address,
        )

        if classification != "open":
            if classification == "closed":
                rows_removed_closed += 1
            else:
                rows_removed_uncertain += 1

            review_rows.append(
                {
                    "cafe_id": source_row["cafe_id"],
                    "display_name": display_name,
                    "street_address": street_address,
                    "classification": classification,
                    "status_evidence": evidence,
                    "match_method": match_method,
                    "notes": "Removed from map output as of March 2026 policy",
                }
            )
            continue

        rows_open_before_coffee_filter += 1
        keep_coffee_row, remove_reason, matched_signals = classify_coffee_suitability(
            source_row=source_row,
            snapshot_by_rsn=snapshot_by_rsn,
            city_latest_by_rsn=city_latest_by_rsn,
        )
        if not keep_coffee_row:
            rows_removed_by_coffee_filter += 1
            coffee_filter_remove_reasons[remove_reason] += 1

            source_flags = ",".join(
                f"{field}={parse_binary_flag(source_row.get(field))}" for field in CURATED_SOURCE_FIELDS
            )
            non_coffee_review_rows.append(
                {
                    "cafe_id": source_row["cafe_id"],
                    "display_name": display_name,
                    "street_address": street_address,
                    "business_type_city": source_row["business_type_city"],
                    "remove_reason": remove_reason,
                    "matched_signals": matched_signals,
                    "source_flags": source_flags,
                    "licence_rsn_or_record_id": source_row["licence_rsn_or_record_id_raw"],
                    "notes": "Removed by coffee-only suitability filter (balanced).",
                }
            )
            continue

        rows_kept_after_coffee_filter += 1

        lat = parse_float(source_row["latitude_raw"])
        lon = parse_float(source_row["longitude_raw"])
        if lat is None or lon is None:
            rows_skipped_no_coords += 1
            continue

        newest_dt: datetime | None = None
        for licence_id in licence_ids:
            match_dt = extractdate_lookup.get(licence_id)
            if match_dt is None:
                continue
            if newest_dt is None or match_dt > newest_dt:
                newest_dt = match_dt

        last_verified_date = newest_dt.date().isoformat() if newest_dt else ""
        if not last_verified_date:
            rows_missing_verified_date += 1

        nearest_disability_parking_m = nearest_distance_m(lat=lat, lon=lon, points=disability_points)
        nearest_parking_meter_m = nearest_distance_m(lat=lat, lon=lon, points=parking_meter_points)
        nearest_rapid_transit_m = nearest_distance_m(lat=lat, lon=lon, points=rapid_transit_points)

        has_disability_parking_nearby = int(
            nearest_disability_parking_m is not None
            and nearest_disability_parking_m <= DISTANCE_THRESHOLD_DISABILITY_M
        )
        has_parking_meter_nearby = int(
            nearest_parking_meter_m is not None
            and nearest_parking_meter_m <= DISTANCE_THRESHOLD_PARKING_METER_M
        )
        has_rapid_transit_nearby = int(
            nearest_rapid_transit_m is not None
            and nearest_rapid_transit_m <= DISTANCE_THRESHOLD_RAPID_TRANSIT_M
        )

        rows_with_disability_parking += has_disability_parking_nearby
        rows_with_parking_meter += has_parking_meter_nearby
        rows_with_rapid_transit += has_rapid_transit_nearby

        cafes_output_rows.append(
            {
                "cafe_id": source_row["cafe_id"],
                "display_name": display_name,
                "street_address": street_address,
                "latitude": lat,
                "longitude": lon,
                # Using source_count as the outlet-score proxy for this beginner version.
                "outlet_score": parse_int(source_row["source_count_raw"]),
                "last_verified_date": last_verified_date,
                "has_disability_parking_nearby": has_disability_parking_nearby,
                "has_parking_meter_nearby": has_parking_meter_nearby,
                "has_rapid_transit_nearby": has_rapid_transit_nearby,
                "nearest_disability_parking_m": nearest_disability_parking_m,
                "nearest_parking_meter_m": nearest_parking_meter_m,
                "nearest_rapid_transit_m": nearest_rapid_transit_m,
                "open_status": "open",
                "open_status_extractdate": open_status_extractdate,
            }
        )
        rows_written_to_map += 1

    cafes_output_rows.sort(key=lambda item: (item["display_name"].lower(), item["street_address"].lower()))

    write_json(OUTPUT_CAFES_JSON, cafes_output_rows)
    write_json(OUTPUT_DISABILITY_POINTS_JSON, disability_points_for_map)
    write_json(OUTPUT_PARKING_METER_POINTS_JSON, parking_meter_points_for_map)
    write_json(OUTPUT_RAPID_TRANSIT_POINTS_JSON, rapid_transit_points_for_map)
    write_review_csv(OUTPUT_REVIEW_CSV, review_rows)
    write_non_coffee_review_csv(OUTPUT_NON_COFFEE_REVIEW_CSV, non_coffee_review_rows)

    print(f"Created: {OUTPUT_CAFES_JSON}")
    print(f"Created: {OUTPUT_DISABILITY_POINTS_JSON}")
    print(f"Created: {OUTPUT_PARKING_METER_POINTS_JSON}")
    print(f"Created: {OUTPUT_RAPID_TRANSIT_POINTS_JSON}")
    print(f"Created: {OUTPUT_REVIEW_CSV}")
    print(f"Created: {OUTPUT_NON_COFFEE_REVIEW_CSV}")
    print(f"Rows read from workbook: {rows_read}")
    print(f"Rows open before coffee filter: {rows_open_before_coffee_filter}")
    print(f"Rows removed by coffee filter: {rows_removed_by_coffee_filter}")
    print(f"Rows kept after coffee filter: {rows_kept_after_coffee_filter}")
    print(f"Rows removed (closed): {rows_removed_closed}")
    print(f"Rows removed (uncertain): {rows_removed_uncertain}")
    print(f"Rows skipped after open+coffee checks (no coordinates): {rows_skipped_no_coords}")
    print(f"Rows written to cafes_map.json: {rows_written_to_map}")
    print(f"Rows kept with missing verified date: {rows_missing_verified_date}")
    print("Coffee filter removals by reason:")
    print(f"- hard_non_cafe_type: {coffee_filter_remove_reasons.get('hard_non_cafe_type', 0)}")
    print(f"- no_coffee_signal: {coffee_filter_remove_reasons.get('no_coffee_signal', 0)}")
    print("")
    print("Open Data records loaded:")
    print(f"- disability-parking: {len(disability_records)} ({disability_source})")
    print(f"- parking-meters (In Service): {len(parking_meter_records)} ({parking_meter_source})")
    print(f"- rapid-transit-stations: {len(rapid_transit_records)} ({rapid_transit_source})")
    print(f"- business-licences snapshot rows: {len(business_licence_rows)} ({business_licence_source})")
    print(f"- business-licences snapshot unique RSNs <= 2026-03-31: {len(snapshot_by_rsn)}")
    print("")
    print("Cafes passing accessibility thresholds (open cafes only):")
    print(f"- Disability parking <= {DISTANCE_THRESHOLD_DISABILITY_M}m: {rows_with_disability_parking}")
    print(f"- Parking meter <= {DISTANCE_THRESHOLD_PARKING_METER_M}m: {rows_with_parking_meter}")
    print(f"- Rapid transit <= {DISTANCE_THRESHOLD_RAPID_TRANSIT_M}m: {rows_with_rapid_transit}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
