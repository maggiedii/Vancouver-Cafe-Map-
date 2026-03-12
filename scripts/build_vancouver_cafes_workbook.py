#!/usr/bin/env python3
"""Build a deduplicated Vancouver cafes workbook from City and article sources."""

from __future__ import annotations

import csv
import datetime as dt
import html
import json
import re
import subprocess
import sys
import unicodedata
import urllib.parse
from collections import defaultdict
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

from bs4 import BeautifulSoup
from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[1]
ARTIFACTS_DIR = ROOT / "artifacts"
SCRIPTS_DIR = ROOT / "scripts"
OUT_XLSX = ROOT / "vancouver_cafes_deduped.xlsx"

CITY_DATASETS = [
    ("business-licences-2013-to-2024", "city_2013_2024"),
    ("business-licences", "city_2024_plus"),
]

CITY_WHERE = (
    "city='Vancouver' and status='Issued' and ("
    "businesstradename like '%Coffee%' or "
    "businesstradename like '%Cafe%' or "
    "businessname like '%Coffee%' or "
    "businessname like '%Cafe%'"
    ")"
)

CITY_SELECT = ",".join(
    [
        "licencersn",
        "businessname",
        "businesstradename",
        "unit",
        "unittype",
        "house",
        "street",
        "city",
        "postalcode",
        "localarea",
        "businesstype",
        "businesssubtype",
        "status",
        "issueddate",
        "extractdate",
        "geo_point_2d",
    ]
)

SOURCE_URLS = {
    "city": (
        "https://opendata.vancouver.ca/explore/dataset/"
        "business-licences-2013-to-2024/table/?disjunctive.status&q=Coffee+Shop"
    ),
    "yelp": (
        "https://www.yelp.ca/search?find_desc=Cafe+With+Outlets&find_loc="
        "Vancouver%2C+BC&dd_referrer=https%3A%2F%2Fwww.google.com%2F"
    ),
    "matador": "https://matadornetwork.com/read/8-best-vancouver-cafes-remote-working/",
    "vandira": "https://www.vandira.com/2025/07/18/vancouver-cafes-to-work-at/",
    "vancouver_coffee_snob": (
        "https://www.vancouvercoffeesnob.com/lists/"
        "the-10-best-coffee-shops-in-vancouver-2023/"
    ),
}

SOURCE_FLAG_COLUMN = {
    "yelp": "source_yelp",
    "matador": "source_matador",
    "vandira": "source_vandira",
    "vancouver_coffee_snob": "source_vancouver_coffee_snob",
}

NON_VANCOUVER_HINTS = [
    "burnaby",
    "richmond",
    "north vancouver",
    "west vancouver",
    "new westminster",
    "surrey",
    "coquitlam",
    "port moody",
    "port coquitlam",
    "delta",
    "chilliwack",
]

VAGUE_HINTS = {
    "various location",
    "various locations",
    "various",
}

FINAL_COLUMNS = [
    "cafe_id",
    "normalized_name",
    "display_name",
    "street_address",
    "city",
    "postal_code",
    "neighbourhood",
    "latitude",
    "longitude",
    "business_type_city",
    "licence_status",
    "licence_rsn_or_record_id",
    "source_city_business_licence",
    "source_yelp",
    "source_matador",
    "source_vandira",
    "source_vancouver_coffee_snob",
    "source_count",
    "matched_source_names",
    "duplicate_group_id",
    "confidence_level",
    "manual_review_needed",
    "notes",
]

MANUAL_REVIEW_COLUMNS = [
    "source_name",
    "possible_match",
    "reason_for_review",
    "source_url",
    "notes",
]

SOURCE_MATCH_COLUMNS = [
    "source",
    "extracted_name",
    "extracted_address",
    "extracted_location_hint",
    "matched_final_cafe_id",
    "match_status",
    "notes",
]


def run_curl(url: str) -> str:
    """Fetch content with curl because SSL cert setup in local Python can vary."""
    cmd = ["curl", "-sSL", "--retry", "2", "--retry-delay", "1", url]
    result = subprocess.run(cmd, capture_output=True, text=True, check=False)
    if result.returncode != 0:
        raise RuntimeError(f"curl failed ({result.returncode}) for URL: {url}\n{result.stderr}")
    return result.stdout


def fetch_json(url: str) -> dict[str, Any]:
    text = run_curl(url)
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"Invalid JSON from URL: {url}\n{text[:500]}") from exc
    if data.get("error_code"):
        raise RuntimeError(f"API error for URL: {url}\n{data}")
    return data


def parse_dt(value: str | None) -> dt.datetime:
    if not value:
        return dt.datetime(1900, 1, 1)
    value = value.replace("Z", "+00:00")
    try:
        return dt.datetime.fromisoformat(value)
    except ValueError:
        return dt.datetime(1900, 1, 1)


def strip_accents(text: str) -> str:
    norm = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in norm if not unicodedata.combining(ch))


def normalize_text(value: str | None) -> str:
    if not value:
        return ""
    value = (
        value.replace("\u2019", "'")
        .replace("\u2018", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("&", " and ")
    )
    value = strip_accents(value.lower())
    value = re.sub(r"[^a-z0-9\s]", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def clean_text(value: str | None) -> str:
    if not value:
        return ""
    value = html.unescape(value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def similarity(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def build_street_address(rec: dict[str, Any]) -> str:
    parts: list[str] = []
    unit = clean_text(rec.get("unit"))
    unit_type = clean_text(rec.get("unittype"))
    house = clean_text(rec.get("house"))
    street = clean_text(rec.get("street"))
    if unit:
        if unit_type:
            parts.append(f"{unit_type} {unit}")
        else:
            parts.append(unit)
    if house:
        parts.append(house)
    if street:
        parts.append(street)
    return " ".join(parts).strip()


def fetch_city_dataset(dataset_id: str, dataset_tag: str) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    offset = 0
    limit = 100
    while True:
        params = {
            "where": CITY_WHERE,
            "select": CITY_SELECT,
            "limit": str(limit),
            "offset": str(offset),
        }
        url = (
            "https://opendata.vancouver.ca/api/explore/v2.1/catalog/datasets/"
            f"{dataset_id}/records?{urllib.parse.urlencode(params, quote_via=urllib.parse.quote)}"
        )
        payload = fetch_json(url)
        batch = payload.get("results", [])
        for rec in batch:
            rec["_dataset"] = dataset_tag
            rows.append(rec)
        offset += len(batch)
        if len(batch) < limit:
            break
    return rows


def canonical_rank(rec: dict[str, Any]) -> tuple[int, int, dt.datetime, dt.datetime, str]:
    dataset_score = 2 if rec.get("_dataset") == "city_2024_plus" else 1
    geo = rec.get("geo_point_2d") or {}
    has_geo = 1 if geo.get("lat") is not None and geo.get("lon") is not None else 0
    extract_dt = parse_dt(rec.get("extractdate"))
    issued_dt = parse_dt(rec.get("issueddate"))
    return (dataset_score, has_geo, extract_dt, issued_dt, clean_text(rec.get("licencersn")))


def prepare_city_records(raw_records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    prepared: list[dict[str, Any]] = []
    for rec in raw_records:
        display_name = clean_text(rec.get("businesstradename")) or clean_text(rec.get("businessname"))
        if not display_name:
            continue
        street_address = build_street_address(rec)
        postal_code = clean_text(rec.get("postalcode"))
        normalized_name = normalize_text(display_name)
        address_key = normalize_text(f"{street_address} {postal_code}".strip())
        # Conservative fallback: never merge records with missing address by name alone.
        if address_key:
            dedupe_key = f"{normalized_name}|{address_key}"
        else:
            dedupe_key = f"{normalized_name}|rsn:{clean_text(rec.get('licencersn'))}"

        rec = dict(rec)
        rec["display_name"] = display_name
        rec["street_address"] = street_address
        rec["postal_code"] = postal_code
        rec["normalized_name"] = normalized_name
        rec["_address_match"] = address_key
        rec["_dedupe_key"] = dedupe_key
        prepared.append(rec)
    return prepared


def dedupe_city_records(prepared: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], int]:
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for rec in prepared:
        grouped[rec["_dedupe_key"]].append(rec)

    final_rows: list[dict[str, Any]] = []
    for idx, key in enumerate(sorted(grouped), start=1):
        group = grouped[key]
        canonical = max(group, key=canonical_rank)
        geo = canonical.get("geo_point_2d") or {}
        duplicate_group_id = f"DG{idx:05d}"
        group_ids = sorted(
            {clean_text(item.get("licencersn")) for item in group if clean_text(item.get("licencersn"))}
        )

        notes = (
            f"Base from {canonical.get('_dataset')}; merged {len(group)} city records"
            if len(group) > 1
            else f"Base from {canonical.get('_dataset')}"
        )

        final_rows.append(
            {
                "cafe_id": f"CAFE{idx:05d}",
                "normalized_name": canonical["normalized_name"],
                "display_name": canonical["display_name"],
                "street_address": canonical["street_address"],
                "city": clean_text(canonical.get("city")),
                "postal_code": canonical["postal_code"],
                "neighbourhood": clean_text(canonical.get("localarea")),
                "latitude": geo.get("lat"),
                "longitude": geo.get("lon"),
                "business_type_city": clean_text(canonical.get("businesstype")),
                "licence_status": clean_text(canonical.get("status")),
                "licence_rsn_or_record_id": clean_text(canonical.get("licencersn")),
                "source_city_business_licence": 1,
                "source_yelp": 0,
                "source_matador": 0,
                "source_vandira": 0,
                "source_vancouver_coffee_snob": 0,
                "source_count": 1,
                "matched_source_names": "",
                "duplicate_group_id": duplicate_group_id,
                "confidence_level": "high",
                "manual_review_needed": "no",
                "notes": notes,
                "_name_match": canonical["normalized_name"],
                "_address_match": canonical["_address_match"],
                "_group_licence_ids": "; ".join(group_ids),
                "_matched_names": set(),
                "_confidence_rank": 3,  # 3=high,2=medium,1=low
            }
        )

    duplicates_removed = len(prepared) - len(final_rows)
    return final_rows, duplicates_removed


def parse_matador_mentions(html_text: str) -> list[dict[str, Any]]:
    soup = BeautifulSoup(html_text, "html.parser")
    article = soup.find("article") or soup
    mentions: list[dict[str, Any]] = []
    for h2 in article.find_all("h2"):
        text = clean_text(h2.get_text(" ", strip=True))
        match = re.match(r"^(\d+)\.\s*(.+)$", text)
        if not match:
            continue
        rank = int(match.group(1))
        if rank < 1 or rank > 8:
            continue
        item = clean_text(match.group(2))
        split = re.split(r"\s+[—-]\s+", item, maxsplit=1)
        name = clean_text(split[0])
        location_hint = clean_text(split[1]) if len(split) > 1 else ""
        mentions.append(
            {
                "source": "matador",
                "extracted_name": name,
                "extracted_address": "",
                "extracted_location_hint": location_hint,
                "source_url": SOURCE_URLS["matador"],
            }
        )
    return mentions


def parse_vandira_mentions(html_text: str) -> list[dict[str, Any]]:
    soup = BeautifulSoup(html_text, "html.parser")
    article = soup.find("article") or soup
    mentions: list[dict[str, Any]] = []
    seen: set[str] = set()
    for h4 in article.find_all("h4"):
        text = clean_text(h4.get_text(" ", strip=True))
        low = text.lower()
        if not text:
            continue
        if low in {"related posts", "write a comment cancel reply"}:
            continue
        if text in seen:
            continue
        seen.add(text)
        name = text
        location_hint = ""
        match = re.match(r"^(.*?)\s+on\s+(.+)$", text, flags=re.IGNORECASE)
        if match:
            name = clean_text(match.group(1))
            location_hint = clean_text(match.group(2))
        mentions.append(
            {
                "source": "vandira",
                "extracted_name": name,
                "extracted_address": "",
                "extracted_location_hint": location_hint,
                "source_url": SOURCE_URLS["vandira"],
            }
        )
        if len(mentions) == 8:
            break
    return mentions


def parse_coffee_snob_rank_name(heading_text: str) -> str:
    heading_text = clean_text(heading_text)
    match = re.match(r"^(\d+)\.\s*(.+)$", heading_text)
    if not match:
        return ""
    rank = int(match.group(1))
    if rank < 1 or rank > 10:
        return ""
    name = clean_text(match.group(2))
    name = re.split(r"\s+[–-]\s+winner\b", name, maxsplit=1, flags=re.IGNORECASE)[0]
    return clean_text(name)


def looks_like_address(text: str) -> bool:
    if not text:
        return False
    has_number = re.search(r"\b\d{2,5}\b", text) is not None
    has_street = re.search(
        r"\b(st|street|ave|avenue|rd|road|dr|drive|blvd|boulevard|way|hwy|highway|marine|broadway|hastings|kingsway)\b",
        text,
        flags=re.IGNORECASE,
    )
    has_city_term = re.search(
        r"\b(vancouver|richmond|burnaby|new westminster|north vancouver|west vancouver|bc)\b",
        text,
        flags=re.IGNORECASE,
    )
    return bool(has_number and has_street and has_city_term)


def parse_coffee_snob_mentions(html_text: str) -> list[dict[str, Any]]:
    soup = BeautifulSoup(html_text, "html.parser")
    content = soup.select_one("div.entry-content") or soup.find("article") or soup
    mentions: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None

    for node in content.find_all(["h3", "h4", "p"]):
        text = clean_text(node.get_text(" ", strip=True))
        if not text:
            continue

        if node.name in {"h3", "h4"}:
            rank_name = parse_coffee_snob_rank_name(text)
            if rank_name:
                if current:
                    mentions.append(current)
                current = {
                    "source": "vancouver_coffee_snob",
                    "extracted_name": rank_name,
                    "extracted_address": "",
                    "extracted_location_hint": "",
                    "source_url": SOURCE_URLS["vancouver_coffee_snob"],
                }
                continue

        if node.name == "p" and current and not current["extracted_address"]:
            if looks_like_address(text):
                current["extracted_address"] = text

    if current:
        mentions.append(current)
    return mentions


def is_vague_hint(hint: str) -> bool:
    hint_norm = normalize_text(hint)
    return not hint_norm or hint_norm in VAGUE_HINTS


def hint_matches_row(hint: str, row: dict[str, Any]) -> bool:
    hint_norm = normalize_text(hint)
    if is_vague_hint(hint):
        return False
    hay = normalize_text(
        " ".join(
            [
                row.get("street_address") or "",
                row.get("neighbourhood") or "",
                row.get("display_name") or "",
            ]
        )
    )
    if hint_norm in hay:
        return True
    tokens = [tok for tok in hint_norm.split() if len(tok) >= 3 and tok not in {"and", "the", "on"}]
    return any(tok in hay for tok in tokens)


def find_non_vancouver_hint(text: str) -> str:
    norm = normalize_text(text)
    for hint in NON_VANCOUVER_HINTS:
        if hint in norm:
            return hint
    return ""


def join_possible_matches(rows: list[dict[str, Any]], limit: int = 3) -> str:
    out: list[str] = []
    for row in rows[:limit]:
        out.append(f"{row['display_name']} | {row['street_address']} | {row['cafe_id']}")
    return " || ".join(out)


def match_mention(
    mention: dict[str, Any],
    city_rows: list[dict[str, Any]],
    city_by_name: dict[str, list[dict[str, Any]]],
) -> dict[str, Any]:
    name_norm = normalize_text(mention["extracted_name"])
    addr_norm = normalize_text(mention["extracted_address"])
    hint_norm = normalize_text(mention["extracted_location_hint"])

    if not name_norm:
        return {"matched": False, "status": "manual_review_missing_name", "reason": "Missing extracted cafe name"}

    non_van = find_non_vancouver_hint(" ".join([mention["extracted_address"], mention["extracted_location_hint"]]))
    if non_van:
        return {
            "matched": False,
            "status": "manual_review_non_vancouver",
            "reason": f"Mention includes non-Vancouver location hint: {non_van}",
        }

    # Rule 1 and 2: match by exact/similar name + same address.
    if addr_norm:
        addr_candidates: list[tuple[float, bool, dict[str, Any]]] = []
        for row in city_rows:
            row_addr = row.get("_address_match", "")
            if not row_addr:
                continue
            if addr_norm in row_addr or row_addr in addr_norm:
                score = similarity(name_norm, row["_name_match"])
                exact_name = name_norm == row["_name_match"]
                addr_candidates.append((score, exact_name, row))
        if addr_candidates:
            addr_candidates.sort(key=lambda item: (item[1], item[0]), reverse=True)
            top_score, top_exact, top_row = addr_candidates[0]
            second_score = addr_candidates[1][0] if len(addr_candidates) > 1 else 0.0
            if top_exact:
                if len([c for c in addr_candidates if c[1]]) == 1:
                    return {
                        "matched": True,
                        "row": top_row,
                        "status": "matched_exact_name_address",
                        "confidence": "high",
                    }
            if top_score >= 0.90 and (len(addr_candidates) == 1 or (top_score - second_score) >= 0.08):
                return {
                    "matched": True,
                    "row": top_row,
                    "status": "matched_similar_name_address",
                    "confidence": "high",
                }
            return {
                "matched": False,
                "status": "manual_review_address_ambiguous",
                "reason": "Address matched multiple similar city records",
                "possible": join_possible_matches([item[2] for item in addr_candidates]),
            }

    # Rule 4: same name with no address only if one obvious record.
    exact_name_rows = city_by_name.get(name_norm, [])
    if exact_name_rows:
        if len(exact_name_rows) == 1:
            row = exact_name_rows[0]
            if hint_norm and not is_vague_hint(hint_norm) and not hint_matches_row(hint_norm, row):
                return {
                    "matched": False,
                    "status": "manual_review_hint_conflict",
                    "reason": "Single name match exists but location hint conflicts",
                    "possible": join_possible_matches(exact_name_rows),
                }
            return {
                "matched": True,
                "row": row,
                "status": "matched_single_obvious_name",
                "confidence": "high",
            }

        hint_filtered = [row for row in exact_name_rows if hint_matches_row(hint_norm, row)]
        if len(hint_filtered) == 1:
            return {
                "matched": True,
                "row": hint_filtered[0],
                "status": "matched_name_plus_hint",
                "confidence": "medium",
            }
        return {
            "matched": False,
            "status": "manual_review_multiple_locations",
            "reason": "Same cafe name has multiple Vancouver locations",
            "possible": join_possible_matches(hint_filtered or exact_name_rows),
        }

    # Rule 2 fallback: fuzzy name candidate only when one obvious winner.
    fuzzy: list[tuple[float, dict[str, Any]]] = []
    for row in city_rows:
        score = similarity(name_norm, row["_name_match"])
        if score >= 0.86:
            fuzzy.append((score, row))
    if fuzzy:
        fuzzy.sort(key=lambda item: item[0], reverse=True)
        top_score, top_row = fuzzy[0]
        second_score = fuzzy[1][0] if len(fuzzy) > 1 else 0.0
        if top_score >= 0.93 and (top_score - second_score) >= 0.08:
            if hint_norm and not is_vague_hint(hint_norm) and not hint_matches_row(hint_norm, top_row):
                return {
                    "matched": False,
                    "status": "manual_review_fuzzy_hint_conflict",
                    "reason": "Fuzzy name match exists but hint conflicts",
                    "possible": join_possible_matches([item[1] for item in fuzzy]),
                }
            return {
                "matched": True,
                "row": top_row,
                "status": "matched_fuzzy_single_obvious",
                "confidence": "medium",
            }
        return {
            "matched": False,
            "status": "manual_review_fuzzy_ambiguous",
            "reason": "Name similarity matched multiple city candidates",
            "possible": join_possible_matches([item[1] for item in fuzzy]),
        }

    return {"matched": False, "status": "manual_review_no_match", "reason": "No reliable city match"}


def apply_source_matching(
    city_rows: list[dict[str, Any]],
    mentions: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    source_matches: list[dict[str, Any]] = []
    manual_review: list[dict[str, Any]] = []
    city_by_name: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in city_rows:
        city_by_name[row["_name_match"]].append(row)

    for mention in mentions:
        source = mention["source"]
        source_name = mention["extracted_name"] or "(missing)"
        source_match_row = {
            "source": source,
            "extracted_name": mention["extracted_name"],
            "extracted_address": mention["extracted_address"],
            "extracted_location_hint": mention["extracted_location_hint"],
            "matched_final_cafe_id": "",
            "match_status": "",
            "notes": "",
        }

        if source == "yelp":
            source_match_row["match_status"] = "blocked"
            source_match_row["notes"] = "Yelp blocked by anti-bot protection (HTTP 403)"
            manual_review.append(
                {
                    "source_name": "Yelp (blocked)",
                    "possible_match": "",
                    "reason_for_review": "HTTP 403 anti-bot; source unavailable",
                    "source_url": SOURCE_URLS["yelp"],
                    "notes": "Provide manual Yelp export/list if Yelp coverage is required.",
                }
            )
            source_matches.append(source_match_row)
            continue

        result = match_mention(mention, city_rows, city_by_name)
        if result.get("matched"):
            row = result["row"]
            source_col = SOURCE_FLAG_COLUMN[source]
            row[source_col] = 1
            row["_matched_names"].add(source_name)
            if result["confidence"] == "medium":
                row["_confidence_rank"] = min(row["_confidence_rank"], 2)
            source_match_row["matched_final_cafe_id"] = row["cafe_id"]
            source_match_row["match_status"] = result["status"]
            source_match_row["notes"] = f"confidence={result['confidence']}"
        else:
            reason = result.get("reason", "Manual review required")
            possible = result.get("possible", "")
            source_match_row["match_status"] = result["status"]
            source_match_row["notes"] = reason
            manual_review.append(
                {
                    "source_name": source_name,
                    "possible_match": possible,
                    "reason_for_review": reason,
                    "source_url": mention["source_url"],
                    "notes": f"source={source}; status={result['status']}",
                }
            )
        source_matches.append(source_match_row)

    # Finalize source flags and confidence labels.
    for row in city_rows:
        row["matched_source_names"] = "; ".join(sorted(row["_matched_names"]))
        row["source_count"] = (
            row["source_city_business_licence"]
            + row["source_yelp"]
            + row["source_matador"]
            + row["source_vandira"]
            + row["source_vancouver_coffee_snob"]
        )
        row["confidence_level"] = {3: "high", 2: "medium", 1: "low"}[row["_confidence_rank"]]
        row["manual_review_needed"] = "yes" if row["confidence_level"] == "low" else "no"
        if row["matched_source_names"]:
            row["notes"] = f"{row['notes']}; matched mentions: {row['matched_source_names']}"

    return source_matches, manual_review


def write_csv(path: Path, rows: list[dict[str, Any]], columns: list[str]) -> None:
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=columns)
        writer.writeheader()
        for row in rows:
            writer.writerow({col: row.get(col, "") for col in columns})


def build_methodology_rows() -> list[tuple[str, str]]:
    return [
        ("Sources used", "City of Vancouver business licences datasets + Matador + Vandira + Vancouver Coffee Snob."),
        ("Yelp", "Blocked by anti-bot protection (HTTP 403); added to manual review."),
        ("City filtering", "city='Vancouver', status='Issued', and strict Coffee/Cafe/Café name filters."),
        ("Deduping", "One row per physical location using normalized name + normalized address key."),
        ("Matching strategy", "Exact name+address first, then similar name+address, then single obvious name-only matches."),
        ("Low-confidence handling", "Ambiguous or unresolved matches are sent to manual_review instead of guessed."),
        ("Coordinates", "Only City-provided coordinates are used; missing values left blank."),
        ("Limitations", "Article mentions with unclear location and blocked Yelp content remain manual-review items."),
    ]


def quality_checks(
    final_rows: list[dict[str, Any]],
    source_matches: list[dict[str, Any]],
    manual_review: list[dict[str, Any]],
    expected_mentions_count: int,
) -> list[str]:
    errors: list[str] = []

    # 1) No duplicate normalized_name + address in final.
    seen_keys: set[str] = set()
    for row in final_rows:
        normalized_street = normalize_text(row["street_address"])
        normalized_postal = normalize_text(row["postal_code"])
        if not normalized_street and not normalized_postal:
            # No address to compare, so this key is not eligible for "same name + address" duplicate checks.
            continue
        key = f"{row['normalized_name']}|{normalized_street}|{normalized_postal}"
        if key in seen_keys:
            errors.append(f"Duplicate final row key found: {key}")
            break
        seen_keys.add(key)

    # 2) No non-Vancouver municipalities in cafes_final.
    bad_city = [row for row in final_rows if normalize_text(row.get("city")) != "vancouver"]
    if bad_city:
        errors.append(f"Found {len(bad_city)} non-Vancouver rows in cafes_final.")

    # 3) Rows with source matches must have at least one non-city source flag.
    for row in final_rows:
        if row["matched_source_names"]:
            non_city_sum = row["source_yelp"] + row["source_matador"] + row["source_vandira"] + row["source_vancouver_coffee_snob"]
            if non_city_sum == 0:
                errors.append(f"Row {row['cafe_id']} has matched_source_names but no non-city source flag.")
                break

    # 4) Every unresolved mention should be in manual review.
    unresolved = sum(1 for row in source_matches if row["match_status"].startswith("manual_review") or row["match_status"] == "blocked")
    if unresolved != len(manual_review):
        errors.append(
            f"Manual review count mismatch: unresolved mentions={unresolved}, manual_review rows={len(manual_review)}"
        )

    # 5) Source matches count must equal extracted mentions count.
    if len(source_matches) != expected_mentions_count:
        errors.append(
            f"source_matches row count mismatch: expected={expected_mentions_count}, actual={len(source_matches)}"
        )

    return errors


def write_workbook(
    final_rows: list[dict[str, Any]],
    manual_review: list[dict[str, Any]],
    source_matches: list[dict[str, Any]],
) -> None:
    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    ws_final = wb.create_sheet("cafes_final")
    ws_final.append(FINAL_COLUMNS)
    for row in final_rows:
        ws_final.append([row.get(col, "") for col in FINAL_COLUMNS])

    ws_manual = wb.create_sheet("manual_review")
    ws_manual.append(MANUAL_REVIEW_COLUMNS)
    for row in manual_review:
        ws_manual.append([row.get(col, "") for col in MANUAL_REVIEW_COLUMNS])

    ws_source = wb.create_sheet("source_matches")
    ws_source.append(SOURCE_MATCH_COLUMNS)
    for row in source_matches:
        ws_source.append([row.get(col, "") for col in SOURCE_MATCH_COLUMNS])

    ws_method = wb.create_sheet("methodology")
    ws_method.append(["section", "details"])
    for section, details in build_methodology_rows():
        ws_method.append([section, details])
    ws_method.append(["run_timestamp_utc", dt.datetime.utcnow().isoformat(timespec="seconds") + "Z"])
    ws_method.append(["base_city_dataset_url", SOURCE_URLS["city"]])
    ws_method.append(["matador_url", SOURCE_URLS["matador"]])
    ws_method.append(["vandira_url", SOURCE_URLS["vandira"]])
    ws_method.append(["vancouver_coffee_snob_url", SOURCE_URLS["vancouver_coffee_snob"]])
    ws_method.append(["yelp_url", SOURCE_URLS["yelp"]])

    wb.save(OUT_XLSX)


def strip_internal_fields(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for row in rows:
        clean_row = {k: v for k, v in row.items() if not k.startswith("_")}
        out.append(clean_row)
    return out


def main() -> int:
    ARTIFACTS_DIR.mkdir(parents=True, exist_ok=True)

    # 1) Fetch City base datasets.
    city_raw: list[dict[str, Any]] = []
    for dataset_id, dataset_tag in CITY_DATASETS:
        fetched = fetch_city_dataset(dataset_id, dataset_tag)
        city_raw.extend(fetched)

    prepared = prepare_city_records(city_raw)
    final_rows, duplicates_removed = dedupe_city_records(prepared)

    # 2) Extract mentions from article sources.
    matador_html = run_curl(SOURCE_URLS["matador"])
    vandira_html = run_curl(SOURCE_URLS["vandira"])
    coffee_snob_html = run_curl(SOURCE_URLS["vancouver_coffee_snob"])

    mentions: list[dict[str, Any]] = []
    mentions.extend(parse_matador_mentions(matador_html))
    mentions.extend(parse_vandira_mentions(vandira_html))
    mentions.extend(parse_coffee_snob_mentions(coffee_snob_html))
    mentions.append(
        {
            "source": "yelp",
            "extracted_name": "",
            "extracted_address": "",
            "extracted_location_hint": "",
            "source_url": SOURCE_URLS["yelp"],
        }
    )

    # 3) Match mentions to City cafes with conservative logic.
    source_matches, manual_review = apply_source_matching(final_rows, mentions)

    # 4) Run quality checks before writing outputs.
    errors = quality_checks(final_rows, source_matches, manual_review, expected_mentions_count=len(mentions))
    if errors:
        for err in errors:
            print(f"QUALITY_CHECK_ERROR: {err}", file=sys.stderr)
        return 1

    # 5) Write optional audit CSVs.
    city_csv_columns = [
        "_dataset",
        "licencersn",
        "businessname",
        "businesstradename",
        "unit",
        "unittype",
        "house",
        "street",
        "city",
        "postalcode",
        "localarea",
        "businesstype",
        "businesssubtype",
        "status",
        "issueddate",
        "extractdate",
        "geo_point_2d",
    ]
    write_csv(ARTIFACTS_DIR / "city_base_raw.csv", city_raw, city_csv_columns)
    write_csv(ARTIFACTS_DIR / "source_mentions_raw.csv", source_matches, SOURCE_MATCH_COLUMNS)
    write_csv(ARTIFACTS_DIR / "manual_review_raw.csv", manual_review, MANUAL_REVIEW_COLUMNS)

    # 6) Write workbook.
    write_workbook(strip_internal_fields(final_rows), manual_review, source_matches)

    # 7) Print summary for terminal users.
    source_contrib = {
        "matador": sum(1 for row in final_rows if row["source_matador"] == 1),
        "vandira": sum(1 for row in final_rows if row["source_vandira"] == 1),
        "vancouver_coffee_snob": sum(1 for row in final_rows if row["source_vancouver_coffee_snob"] == 1),
        "yelp": sum(1 for row in final_rows if row["source_yelp"] == 1),
    }

    print(f"Workbook written: {OUT_XLSX}")
    print(f"Final cafes: {len(final_rows)}")
    print(f"Duplicates removed: {duplicates_removed}")
    print(f"Manual review items: {len(manual_review)}")
    print(f"Source contributions: {source_contrib}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
