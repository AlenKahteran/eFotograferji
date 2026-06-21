from __future__ import annotations

import json
import time
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET

import requests


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "data" / "eFotograf-objava-seznama-na-spletu_11.6.26.xlsx"
OUT = ROOT / "data" / "location-coordinates.json"
MUNICIPALITY_COORDS = ROOT / "data" / "municipality-coordinates.json"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

MUNICIPALITY_ALIASES = {
    "Ljubjana": "Ljubljana",
    "Rače-Fram": "Rače - Fram",
    "Gorenja vas": "Gorenja vas - Poljane",
    "Izola-Isola": "Izola",
    "Šentilj v Slov. goricah": "Šentilj",
    "Šempeter - Vrtojba": "Šempeter-Vrtojba",
    "Renče - Vogrsko": "Renče-Vogrsko",
    "Hrpelje - Kozina": "Hrpelje-Kozina",
    "Miklavž na Dravskem polju": "Miklavž na Dravskem Polju",
}


def clean(value: str) -> str:
    return " ".join(str(value or "").replace("\u00a0", " ").split())


def location_key(municipality: str, address: str) -> str:
    return f"{municipality}||{address}"


def colnum(cell: str) -> int:
    letters = "".join(c for c in cell if c.isalpha())
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch.upper()) - 64
    return n


def read_rows() -> list[dict[str, str]]:
    with ZipFile(WORKBOOK) as zf:
        shared_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        shared = [
            "".join(t.text or "" for t in si.iter(f"{NS}t"))
            for si in shared_root.findall(f"{NS}si")
        ]
        sheet = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        header: dict[int, str] = {}
        rows: list[dict[str, str]] = []

        for row in sheet.findall(f".//{NS}sheetData/{NS}row"):
            values: dict[int, str] = {}
            for cell in row.findall(f"{NS}c"):
                value = cell.find(f"{NS}v")
                if value is None:
                    continue
                text = shared[int(value.text)] if cell.attrib.get("t") == "s" else value.text or ""
                values[colnum(cell.attrib.get("r", ""))] = clean(text)

            row_number = int(row.attrib.get("r", "0"))
            if row_number == 1:
                header = values
                continue

            named = {header.get(index, str(index)): value for index, value in values.items()}
            if any(named.values()):
                rows.append(named)

    return rows


def query_candidates(municipality: str, address: str) -> list[str]:
    candidates: list[str] = []
    address_parts = [part.strip() for part in address.split(",") if part.strip()]

    if len(address_parts) > 1:
        reversed_address = ", ".join([address_parts[-1], *address_parts[:-1]])
        candidates.append(reversed_address)
        if municipality and municipality not in reversed_address:
            candidates.append(f"{reversed_address}, {municipality}")

    if municipality and municipality not in address:
        candidates.append(f"{address}, {municipality}")
    candidates.append(address)

    with_country: list[str] = []
    for candidate in candidates:
        with_country.append(f"{candidate}, Slovenija")
        with_country.append(f"{candidate}, Slovenia")

    return list(dict.fromkeys(with_country))


def geocode(session: requests.Session, query: str) -> dict | None:
    response = session.get(
        "https://nominatim.openstreetmap.org/search",
        params={
            "format": "jsonv2",
            "limit": 1,
            "q": query,
            "countrycodes": "si",
            "accept-language": "sl,en",
            "addressdetails": 1,
        },
        headers={"User-Agent": "digitalni-fotoaparaterji-address-cache/1.0"},
        timeout=25,
    )
    response.raise_for_status()
    data = response.json()
    return data[0] if data else None


def should_retry_cached(key: str, cached: dict) -> bool:
    if not cached.get("lat") or not cached.get("lon"):
        return True
    if cached.get("missingExactAddress"):
        return True

    municipality, address = key.split("||", 1)
    query = cached.get("geocodeQuery", "")
    has_context = "," in address or not municipality or municipality in address or municipality in query
    return not has_context


def main() -> None:
    rows = read_rows()
    municipalities = json.loads(MUNICIPALITY_COORDS.read_text(encoding="utf-8"))
    cache = json.loads(OUT.read_text(encoding="utf-8")) if OUT.exists() else {}
    grouped: dict[str, list[dict[str, str]]] = defaultdict(list)

    for row in rows:
        municipality = clean(row.get("OBČINA", ""))
        normalized = MUNICIPALITY_ALIASES.get(municipality, municipality)
        address = clean(row.get("NASLOV", ""))
        if not normalized or not address:
            continue
        grouped[location_key(normalized, address)].append(row)

    session = requests.Session()
    totals = Counter()

    for index, key in enumerate(sorted(grouped), start=1):
        if key in cache and not should_retry_cached(key, cache[key]):
            totals["cached"] += 1
            continue

        municipality, address = key.split("||", 1)
        result = None
        used_query = ""

        for query in query_candidates(municipality, address):
            result = geocode(session, query)
            print(f"[{index}/{len(grouped)}] {query} -> {bool(result)}", flush=True)
            used_query = query
            if result:
                break
            time.sleep(1.1)

        if result:
            cache[key] = {
                "address": address,
                "municipality": municipality,
                "lat": float(result["lat"]),
                "lon": float(result["lon"]),
                "count": len(grouped[key]),
                "displayName": result.get("display_name", ""),
                "geocodeQuery": used_query,
                "source": "Nominatim/OpenStreetMap",
            }
            totals["geocoded"] += 1
        else:
            fallback = municipalities.get(municipality, {})
            cache[key] = {
                "address": address,
                "municipality": municipality,
                "lat": fallback.get("lat"),
                "lon": fallback.get("lon"),
                "count": len(grouped[key]),
                "missingExactAddress": True,
                "source": "Municipality fallback",
            }
            totals["fallback"] += 1

        OUT.write_text(json.dumps(cache, ensure_ascii=False, indent=2, sort_keys=True) + "\n", encoding="utf-8")
        time.sleep(1.1)

    OUT.write_text(json.dumps(cache, ensure_ascii=False, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    print(f"locations: {len(grouped)}")
    print(dict(totals))


if __name__ == "__main__":
    main()
