"""
Cafe & Restaurant Finder — Overpass API (OpenStreetMap)
Usage: python cafe_scraper.py
"""

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import time
import sys

# ─────────────────────────────────────────
# 1. GEOCODE: city name → lat/lon bounding box
# ─────────────────────────────────────────
def geocode_city(city_name: str) -> dict | None:
    url = "https://nominatim.openstreetmap.org/search"
    params = {"q": city_name, "format": "json", "limit": 1}
    headers = {"User-Agent": "CafeScraper/1.0"}
    resp = requests.get(url, params=params, headers=headers, timeout=10)
    resp.raise_for_status()
    results = resp.json()
    if not results:
        return None
    r = results[0]
    bb = r["boundingbox"]  # [south, north, west, east]
    return {
        "display_name": r["display_name"],
        "lat": float(r["lat"]),
        "lon": float(r["lon"]),
        "south": float(bb[0]),
        "north": float(bb[1]),
        "west":  float(bb[2]),
        "east":  float(bb[3]),
    }

# ─────────────────────────────────────────
# 2. FETCH places via Overpass API
# ─────────────────────────────────────────
def fetch_places(city_info: dict) -> list[dict]:
    lat, lon = city_info["lat"], city_info["lon"]
    url = "https://overpass-api.de/api/interpreter"
    all_elements = []

    # Fetch in smaller chunks to avoid timeouts on dense cities
    for amenity in ["cafe", "restaurant", "fast_food"]:
        for radius_km in [5, 8, 12]:
            radius_m = radius_km * 1000
            query = f"""
            [out:json][timeout:90];
            (
              node["amenity"="{amenity}"](around:{radius_m},{lat},{lon});
              way["amenity"="{amenity}"](around:{radius_m},{lat},{lon});
            );
            out center tags;
            """
            try:
                print(f"   Fetching {amenity.replace('_',' ')}s (radius {radius_km}km)...")
                resp = requests.post(url, data={"data": query}, timeout=120)
                resp.raise_for_status()
                all_elements.extend(resp.json().get("elements", []))
                break  # success — no need to try smaller radius
            except requests.exceptions.HTTPError as e:
                if "504" in str(e) or "429" in str(e):
                    if radius_km == 12:
                        print(f"   ⚠️  Could not fetch {amenity}s, skipping.")
                    else:
                        print(f"   ⏳ Timeout, retrying with smaller radius...")
                        time.sleep(5)
                else:
                    raise

    elements = all_elements

    places = []
    seen = set()

    for el in elements:
        tags = el.get("tags", {})
        name = tags.get("name", "").strip()
        if not name or name in seen:
            continue
        seen.add(name)

        # coordinates (node vs way)
        if el["type"] == "node":
            lat, lon = el.get("lat"), el.get("lon")
        else:
            center = el.get("center", {})
            lat, lon = center.get("lat"), center.get("lon")

        places.append({
            "Name":       name,
            "Type":       tags.get("amenity", "").replace("_", " ").title(),
            "Cuisine":    tags.get("cuisine", "N/A").replace(";", ", ").title(),
            "Address":    build_address(tags),
            "Phone":      tags.get("phone") or tags.get("contact:phone") or "N/A",
            "Website":    tags.get("website") or tags.get("contact:website") or "N/A",
            "Opening Hours": tags.get("opening_hours", "N/A"),
            "Latitude":   lat,
            "Longitude":  lon,
            "Google Maps": f"https://maps.google.com/?q={lat},{lon}" if lat else "N/A",
        })

    return places

def build_address(tags: dict) -> str:
    parts = [
        tags.get("addr:housenumber", ""),
        tags.get("addr:street", ""),
        tags.get("addr:suburb", ""),
        tags.get("addr:city", ""),
        tags.get("addr:postcode", ""),
    ]
    addr = ", ".join(p for p in parts if p)
    return addr if addr else "N/A"

# ─────────────────────────────────────────
# 3. EXPORT to Excel
# ─────────────────────────────────────────
def export_excel(places: list[dict], city_name: str, output_path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Results"

    # ── Styles ──
    header_fill   = PatternFill("solid", fgColor="1A1A2E")
    header_font   = Font(bold=True, color="00D4AA", name="Arial", size=11)
    row_fill_even = PatternFill("solid", fgColor="F0F8FF")
    row_fill_odd  = PatternFill("solid", fgColor="FFFFFF")
    link_font     = Font(color="0563C1", underline="single", name="Arial", size=10)
    center        = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left          = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin          = Side(style="thin", color="CCCCCC")
    border        = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── Title row ──
    ws.merge_cells("A1:J1")
    ws["A1"] = f"Cafes & Restaurants — {city_name.title()}   ({len(places)} results)"
    ws["A1"].font  = Font(bold=True, size=14, color="1A1A2E", name="Arial")
    ws["A1"].fill  = PatternFill("solid", fgColor="00D4AA")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # ── Header row ──
    columns = ["Name", "Type", "Cuisine", "Address", "Phone",
               "Website", "Opening Hours", "Latitude", "Longitude", "Google Maps"]
    col_widths = [30, 14, 18, 40, 18, 30, 25, 12, 12, 45]

    for col_idx, (col_name, width) in enumerate(zip(columns, col_widths), start=1):
        cell = ws.cell(row=2, column=col_idx, value=col_name)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center
        cell.border    = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[2].height = 22

    # ── Data rows ──
    for row_idx, place in enumerate(places, start=3):
        fill = row_fill_even if row_idx % 2 == 0 else row_fill_odd
        values = [
            place["Name"], place["Type"], place["Cuisine"],
            place["Address"], place["Phone"], place["Website"],
            place["Opening Hours"], place["Latitude"], place["Longitude"],
            place["Google Maps"],
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill      = fill
            cell.border    = border
            cell.alignment = left
            cell.font      = Font(name="Arial", size=10)

        # Hyperlink Google Maps
        maps_url = place["Google Maps"]
        if maps_url != "N/A":
            maps_cell = ws.cell(row=row_idx, column=10)
            maps_cell.hyperlink = maps_url
            maps_cell.value     = "📍 Open in Maps"
            maps_cell.font      = link_font

    # ── Freeze panes & auto-filter ──
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(columns))}{len(places)+2}"

    wb.save(output_path)
    print(f"\n✅  Saved → {output_path}  ({len(places)} places)")

# ─────────────────────────────────────────
# 4. MAIN
# ─────────────────────────────────────────
def main():
    print("=" * 50)
    print("  🍵 Cafe & Restaurant Finder")
    print("=" * 50)
    city_name = input("\nEnter city name: ").strip()
    if not city_name:
        print("No city entered. Exiting.")
        sys.exit(1)

    print(f"\n🔍 Geocoding '{city_name}'...")
    city_info = geocode_city(city_name)
    if not city_info:
        print(f"❌  Could not find city: {city_name}")
        sys.exit(1)
    print(f"📍 Found: {city_info['display_name']}")

    print("⏳  Fetching cafes & restaurants (this may take 15–30 sec)...")
    places = fetch_places(city_info)

    if not places:
        print("⚠️   No results found. Try a larger/different city name.")
        sys.exit(0)

    print(f"✅  Found {len(places)} places!")

    safe_name  = city_name.lower().replace(" ", "_")
    output_path = f"{safe_name}_cafes_restaurants.xlsx"
    export_excel(places, city_name, output_path)

if __name__ == "__main__":
    main()