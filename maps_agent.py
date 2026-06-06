#!/usr/bin/env python3
"""
Maps Location Agent
===================
A general-purpose CLI agent that converts any trip location dataset into
import-ready files for Google My Maps + a visual browser guide.

Supports input formats:
  - JSON  (recommended, see examples/template.json)
  - CSV   (Name, Category, Day, Address, Lat, Lng, Notes columns)
  - DOCX  (extracts bold/heading lines as location names, requires python-docx)

Usage:
  python maps_agent.py --input examples/serbia_trip.json
  python maps_agent.py --input my_locations.csv --trip-name "Paris 2026"
  python maps_agent.py --interactive

Outputs (in ./output/<trip-name>/):
  *.csv       — Google My Maps import
  *.kml       — Google Earth / My Maps import
  *.geojson   — Web maps (Leaflet, Mapbox)
  *.html      — Clickable Google Maps links (RTL Hebrew UI)
  HOW_TO_IMPORT.html — Visual step-by-step guide
  README_HE.md — Hebrew instructions
"""

import argparse
import csv
import json
import os
import sys
import time
import xml.etree.ElementTree as ET
from pathlib import Path
from urllib.parse import quote_plus

# ── Encoding fix for Windows terminals ────────────────────────────────────────
import io
if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

# ── Constants ──────────────────────────────────────────────────────────────────
AGENT_VERSION = "1.0.0"
AGENT_NAME    = "Maps Location Agent"
DEFAULT_OUT   = Path(__file__).parent / "output"

CATEGORY_ICONS = {
    "Airport":    "http://maps.google.com/mapfiles/kml/shapes/airports.png",
    "Hotel":      "http://maps.google.com/mapfiles/kml/shapes/lodging.png",
    "City":       "http://maps.google.com/mapfiles/kml/shapes/flag.png",
    "Attraction": "http://maps.google.com/mapfiles/kml/shapes/star.png",
    "Nature":     "http://maps.google.com/mapfiles/kml/shapes/parks.png",
    "Waterfall":  "http://maps.google.com/mapfiles/kml/shapes/water.png",
    "Viewpoint":  "http://maps.google.com/mapfiles/kml/shapes/camera.png",
    "Village":    "http://maps.google.com/mapfiles/kml/shapes/homegardenbusiness.png",
    "Restaurant": "http://maps.google.com/mapfiles/kml/shapes/dining.png",
    "Museum":     "http://maps.google.com/mapfiles/kml/shapes/arts.png",
    "Beach":      "http://maps.google.com/mapfiles/kml/shapes/water.png",
    "Mountain":   "http://maps.google.com/mapfiles/kml/shapes/parks.png",
}

# ── Helpers ────────────────────────────────────────────────────────────────────
def log(msg, level="INFO"):
    print(f"[{level}] {msg}")

def maps_search_url(name, address):
    return f"https://www.google.com/maps/search/?api=1&query={quote_plus(f'{name}, {address}')}"

def maps_dir_url(prev_name, prev_addr, curr_name, curr_addr):
    o = quote_plus(f"{prev_name}, {prev_addr}")
    d = quote_plus(f"{curr_name}, {curr_addr}")
    return f"https://www.google.com/maps/dir/?api=1&origin={o}&destination={d}&travelmode=driving"

def nominatim_geocode(name, address):
    from urllib.request import urlopen, Request
    query = quote_plus(f"{name}, {address}")
    url = f"https://nominatim.openstreetmap.org/search?q={query}&format=json&limit=1"
    try:
        req = Request(url, headers={"User-Agent": f"MapsLocationAgent/{AGENT_VERSION}"})
        with urlopen(req, timeout=8) as r:
            data = json.loads(r.read())
        if data:
            return float(data[0]["lat"]), float(data[0]["lon"])
    except Exception as e:
        log(f"Nominatim error for '{name}': {e}", "WARN")
    return None, None

def google_geocode(name, address, api_key):
    from urllib.request import urlopen
    query = quote_plus(f"{name}, {address}")
    url = f"https://maps.googleapis.com/maps/api/geocode/json?address={query}&key={api_key}"
    try:
        with urlopen(url, timeout=8) as r:
            data = json.loads(r.read())
        if data.get("results"):
            loc = data["results"][0]["geometry"]["location"]
            return loc["lat"], loc["lng"]
    except Exception as e:
        log(f"Google geocode error for '{name}': {e}", "WARN")
    return None, None

# ── Input parsers ──────────────────────────────────────────────────────────────
def load_json(path):
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    trip_name = data.get("trip_name", Path(path).stem)
    locations = data.get("locations", [])
    return trip_name, locations

def load_csv(path, trip_name=None):
    locations = []
    with open(path, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            locations.append({
                "name":     row.get("Name", row.get("name", "")),
                "name_he":  row.get("Name_he", row.get("name_he", "")),
                "category": row.get("Category", row.get("category", "Place")),
                "day":      int(row.get("Day", row.get("day", 0)) or 0),
                "day_label":row.get("Day Label", row.get("day_label", "")),
                "address":  row.get("Address", row.get("address", "")),
                "lat":      float(row.get("Latitude", row.get("lat", 0)) or 0),
                "lng":      float(row.get("Longitude", row.get("lng", 0)) or 0),
                "notes":    row.get("Notes", row.get("notes", "")),
                "notes_en": row.get("Notes_en", row.get("notes_en", "")),
            })
    return trip_name or Path(path).stem, locations

def load_docx(path, trip_name=None):
    """Extract location names from DOCX headings and bold text."""
    try:
        from docx import Document
    except ImportError:
        log("python-docx not installed. Run: pip install python-docx", "ERROR")
        sys.exit(1)
    doc = Document(path)
    locations = []
    day = 0
    for para in doc.paragraphs:
        style = para.style.name.lower()
        text  = para.text.strip()
        if not text:
            continue
        if "heading 1" in style:
            day += 1
        elif "heading 2" in style or any(r.bold for r in para.runs):
            locations.append({
                "name": text, "name_he": "", "category": "Place",
                "day": day, "day_label": f"Day {day}",
                "address": text + ", Serbia",
                "lat": None, "lng": None,
                "notes": "", "notes_en": "",
            })
    return trip_name or Path(path).stem, locations

def interactive_input():
    """Prompt user to enter locations interactively."""
    print("\nMaps Location Agent — Interactive Mode")
    print("Type location details. Press Enter with no name to finish.\n")
    trip_name = input("Trip name: ").strip() or "My Trip"
    locations = []
    day = 1
    while True:
        name = input(f"\nLocation name (or Enter to finish): ").strip()
        if not name:
            break
        address  = input(f"  Address/City, Country: ").strip()
        category = input(f"  Category [Place/Hotel/Airport/Nature/...]: ").strip() or "Place"
        notes    = input(f"  Notes (optional): ").strip()
        locations.append({
            "name": name, "name_he": "", "category": category,
            "day": day, "day_label": f"Day {day}",
            "address": address or name,
            "lat": None, "lng": None,
            "notes": notes, "notes_en": notes,
        })
        next_day = input("  Same day? [Y/n]: ").strip().lower()
        if next_day == "n":
            day += 1
    return trip_name, locations

# ── Enrichment ─────────────────────────────────────────────────────────────────
def enrich(locations, api_key="", provider="nominatim"):
    geocoded = 0
    for i, loc in enumerate(locations):
        loc["maps_url"] = maps_search_url(loc["name"], loc["address"])
        loc["dir_url"]  = maps_dir_url(
            locations[i-1]["name"], locations[i-1]["address"],
            loc["name"], loc["address"]
        ) if i > 0 else ""

        if not loc.get("lat") or not loc.get("lng"):
            log(f"Geocoding: {loc['name']}…")
            if api_key and provider == "google":
                lat, lng = google_geocode(loc["name"], loc["address"], api_key)
            else:
                lat, lng = nominatim_geocode(loc["name"], loc["address"])
                time.sleep(1.1)
            if lat and lng:
                loc["lat"], loc["lng"] = lat, lng
                geocoded += 1
                log(f"  → {lat:.5f}, {lng:.5f}")
            else:
                loc["lat"], loc["lng"] = 0.0, 0.0
                log(f"  → could not geocode", "WARN")
        else:
            geocoded += 1
    return geocoded

# ── Writers ────────────────────────────────────────────────────────────────────
def write_csv(locations, out_dir, trip_name):
    path = out_dir / f"{trip_name.replace(' ', '_')}_locations.csv"
    fields = ["Name","Category","Day","Day Label","Address",
              "Latitude","Longitude","Google Maps Link","Directions Link","Notes"]
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        for loc in locations:
            w.writerow({
                "Name": loc["name"], "Category": loc["category"],
                "Day": loc["day"], "Day Label": loc.get("day_label",""),
                "Address": loc["address"],
                "Latitude": loc.get("lat",""), "Longitude": loc.get("lng",""),
                "Google Maps Link": loc.get("maps_url",""),
                "Directions Link": loc.get("dir_url",""),
                "Notes": loc.get("notes_en", loc.get("notes","")),
            })
    log(f"CSV -> {path}")
    return path

def write_kml(locations, out_dir, trip_name):
    path = out_dir / f"{trip_name.replace(' ', '_')}_locations.kml"
    kml  = ET.Element("kml", xmlns="http://www.opengis.net/kml/2.2")
    doc  = ET.SubElement(kml, "Document")
    ET.SubElement(doc, "name").text = trip_name
    ET.SubElement(doc, "description").text = f"Generated by {AGENT_NAME} v{AGENT_VERSION}"

    # Styles
    for sid, href in CATEGORY_ICONS.items():
        s = ET.SubElement(doc, "Style", id=sid.lower())
        ET.SubElement(ET.SubElement(s, "IconStyle"), "Icon")
        doc.find(f"Style[@id='{sid.lower()}']/IconStyle/Icon")
        icon_el = doc.find(f".//Style[@id='{sid.lower()}']/IconStyle/Icon")
        ET.SubElement(icon_el, "href").text = href

    # Group by day
    days = sorted(set(loc["day"] for loc in locations))
    for day in days:
        folder = ET.SubElement(doc, "Folder")
        day_locs = [l for l in locations if l["day"] == day]
        label = day_locs[0].get("day_label") or (f"Day {day}" if day else "Other")
        ET.SubElement(folder, "name").text = label
        for loc in day_locs:
            pm = ET.SubElement(folder, "Placemark")
            ET.SubElement(pm, "name").text = loc["name"]
            ET.SubElement(pm, "description").text = (
                f"<![CDATA[<b>{loc.get('name_he', loc['name'])}</b><br/>"
                f"Category: {loc['category']}<br/>"
                f"Address: {loc['address']}<br/><br/>"
                f"{loc.get('notes','')}<br/><br/>"
                f"<a href=\"{loc.get('maps_url','')}\">Open in Google Maps</a>]]>"
            )
            ET.SubElement(pm, "styleUrl").text = f"#{loc['category'].lower()}"
            coords = ET.SubElement(ET.SubElement(pm, "Point"), "coordinates")
            coords.text = f"{loc.get('lng',0)},{loc.get('lat',0)},0"

    tree = ET.ElementTree(kml)
    ET.indent(tree, space="  ")
    with open(path, "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8"?>\n')
        tree.write(f, encoding="unicode", xml_declaration=False)
    log(f"KML -> {path}")
    return path

def write_geojson(locations, out_dir, trip_name):
    path = out_dir / f"{trip_name.replace(' ', '_')}_locations.geojson"
    features = [{
        "type": "Feature",
        "geometry": {"type": "Point", "coordinates": [loc.get("lng",0), loc.get("lat",0)]},
        "properties": {
            "name": loc["name"], "name_he": loc.get("name_he",""),
            "category": loc["category"], "day": loc["day"],
            "day_label": loc.get("day_label",""), "address": loc["address"],
            "notes": loc.get("notes",""), "notes_en": loc.get("notes_en",""),
            "google_maps_url": loc.get("maps_url",""),
            "directions_url":  loc.get("dir_url",""),
        },
    } for loc in locations]
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"type": "FeatureCollection", "features": features}, f, ensure_ascii=False, indent=2)
    log(f"GeoJSON -> {path}")
    return path

def write_html(locations, out_dir, trip_name):
    path = out_dir / f"{trip_name.replace(' ', '_')}_google_maps_links.html"
    rows_by_day = {}
    for loc in locations:
        rows_by_day.setdefault(loc["day"], []).append(loc)

    parts = [f"""<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>{trip_name} — Google Maps Links</title>
<link rel="icon" href="../icon.svg" type="image/svg+xml"/>
<style>
  body{{font-family:Arial,sans-serif;background:#0d1117;color:#eee;margin:0;padding:20px}}
  h1{{color:#58a6ff;text-align:center;font-size:24px}}
  h1 img{{vertical-align:middle;margin-left:10px;width:36px}}
  h2{{color:#f0883e;border-bottom:2px solid #f0883e;padding-bottom:4px;margin-top:32px}}
  table{{width:100%;border-collapse:collapse;background:#161b22;border-radius:8px;
         overflow:hidden;box-shadow:0 1px 4px #0004;margin-bottom:28px}}
  th{{background:#21262d;color:#8b949e;padding:10px 12px;text-align:right;font-size:13px}}
  td{{padding:8px 12px;border-bottom:1px solid #21262d;vertical-align:top;font-size:14px}}
  tr:last-child td{{border:none}}
  a{{color:#58a6ff;text-decoration:none}}
  a:hover{{text-decoration:underline}}
  .badge{{display:inline-block;padding:2px 8px;border-radius:12px;font-size:11px;
           font-weight:bold;color:#fff}}
  .Airport{{background:#546e7a}}.Hotel{{background:#c2185b}}.City{{background:#388e3c}}
  .Attraction{{background:#f57c00}}.Nature{{background:#00897b}}.Waterfall{{background:#1976d2}}
  .Viewpoint{{background:#7b1fa2}}.Village{{background:#5d4037}}.Place{{background:#455a64}}
  .Restaurant{{background:#d32f2f}}.Museum{{background:#303f9f}}.Beach{{background:#0288d1}}
  footer{{text-align:center;color:#444;font-size:12px;margin-top:40px}}
</style>
</head>
<body>
<h1>
  <img src="../icon.svg" alt="icon"/>
  {trip_name} — Google Maps Links
</h1>
<p style="text-align:center;color:#8b949e;font-size:14px">
  לחץ על שם המיקום לפתיחה ב-Google Maps &nbsp;|&nbsp;
  לחץ על "ניווט" לפתיחת מסלול נהיגה
</p>
"""]
    for day in sorted(rows_by_day.keys()):
        day_locs = rows_by_day[day]
        label = day_locs[0].get("day_label") or (f"Day {day}" if day else "All Locations")
        parts.append(f"<h2>{label}</h2>\n")
        parts.append("""<table><thead><tr>
<th>שם</th><th>קטגוריה</th><th>כתובת</th>
<th>Google Maps</th><th>ניווט מהנקודה הקודמת</th><th>הערות</th>
</tr></thead><tbody>\n""")
        for loc in day_locs:
            cat = loc["category"]
            nav = (f'<a href="{loc["dir_url"]}" target="_blank">&#9748; ניווט</a>'
                   if loc.get("dir_url") else "—")
            note = loc.get("notes", "") or loc.get("notes_en","")
            parts.append(
                f'<tr>'
                f'<td><a href="{loc["maps_url"]}" target="_blank">{loc["name"]}</a></td>'
                f'<td><span class="badge {cat}">{cat}</span></td>'
                f'<td>{loc["address"]}</td>'
                f'<td><a href="{loc["maps_url"]}" target="_blank">&#128205; פתח</a></td>'
                f'<td>{nav}</td>'
                f'<td style="font-size:12px;color:#8b949e">{note}</td>'
                f'</tr>\n'
            )
        parts.append("</tbody></table>\n")

    parts.append(f'<footer>Generated by {AGENT_NAME} v{AGENT_VERSION}</footer>\n</body></html>')
    with open(path, "w", encoding="utf-8") as f:
        f.writelines(parts)
    log(f"HTML -> {path}")
    return path

def write_import_guide(out_dir, trip_name, csv_path):
    path = out_dir / "HOW_TO_IMPORT.html"
    content = f"""<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="UTF-8"/>
<title>ייבוא ל-Google My Maps — {trip_name}</title>
<link rel="icon" href="../icon.svg" type="image/svg+xml"/>
<style>
  body{{font-family:Arial,sans-serif;background:#0d1117;color:#eee;margin:0;padding:24px}}
  h1{{color:#58a6ff;text-align:center}}
  h1 img{{vertical-align:middle;width:40px;margin-left:10px}}
  .btn{{display:block;text-align:center;background:#238636;color:#fff;font-size:18px;
         font-weight:bold;padding:16px 32px;border-radius:10px;text-decoration:none;
         margin:24px auto;max-width:420px}}
  .btn:hover{{background:#2ea043}}
  .steps{{max-width:780px;margin:0 auto}}
  .step{{background:#161b22;border-radius:10px;padding:18px 22px;margin-bottom:18px;
          border-left:5px solid #58a6ff;display:flex;gap:18px;align-items:flex-start}}
  .num{{background:#58a6ff;color:#000;font-weight:bold;font-size:22px;border-radius:50%;
         width:44px;height:44px;display:flex;align-items:center;justify-content:center;
         flex-shrink:0}}
  .content h2{{margin:0 0 8px;color:#fff;font-size:16px}}
  .hl{{background:#0d419d;border:1px solid #58a6ff;border-radius:6px;
        padding:6px 12px;display:inline-block;color:#79c0ff;font-weight:bold;margin-top:6px}}
  .file{{background:#0d1117;border:1px solid #30363d;border-radius:6px;padding:8px 12px;
          font-family:monospace;font-size:12px;color:#7ee787;margin-top:8px;
          word-break:break-all;cursor:pointer}}
  .note{{background:#1c2b1a;border:1px solid #3fb950;border-radius:8px;padding:14px 18px;
          margin:24px auto;max-width:780px;color:#7ee787;font-size:14px}}
  .ar{{color:#58a6ff;margin:0 4px}}
</style>
</head>
<body>
<h1><img src="../icon.svg" alt=""/>{trip_name} — ייבוא ל-Google My Maps</h1>
<a class="btn" href="https://www.google.com/maps/d/" target="_blank">
  &#127758; פתח Google My Maps ←
</a>
<div class="steps">
  <div class="step"><div class="num">1</div><div class="content">
    <h2>צור מפה חדשה</h2>
    <p>לחץ על הכפתור:</p>
    <div class="hl">+ Create a new map</div>
  </div></div>
  <div class="step"><div class="num">2</div><div class="content">
    <h2>לחץ "Import" בפאנל השמאלי</h2>
    <p>מתחת ל-"Untitled layer" תופיע הכתובת:</p>
    <div class="hl">Import</div>
  </div></div>
  <div class="step"><div class="num">3</div><div class="content">
    <h2>בחר את קובץ ה-CSV</h2>
    <div class="file" title="לחץ להעתקה" onclick="navigator.clipboard.writeText(this.innerText)">{csv_path}</div>
    <p style="margin-top:10px">
      Location column <span class="ar">→</span> <b>Address</b><br/>
      Title column <span class="ar">→</span> <b>Name</b>
    </p>
  </div></div>
  <div class="step"><div class="num">4</div><div class="content">
    <h2>לחץ Finish</h2>
    <div class="hl">Finish</div>
    <p style="margin-top:8px">✅ כל המיקומים יופיעו על המפה!</p>
  </div></div>
</div>
<div class="note">
  <b>&#128241; על הטלפון:</b><br/>
  Google Maps <span class="ar">→</span> תמונת פרופיל
  <span class="ar">→</span> Saved <span class="ar">→</span> Maps
  <span class="ar">→</span> <b>"{trip_name}"</b>
</div>
<footer style="text-align:center;color:#444;font-size:12px;margin-top:32px">
  Generated by {AGENT_NAME} v{AGENT_VERSION}
</footer>
</body></html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)
    log(f"Guide -> {path}")
    return path

# ── Main ───────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        prog="maps_agent",
        description=f"{AGENT_NAME} v{AGENT_VERSION} — Convert trip locations to Google My Maps files",
    )
    parser.add_argument("--input",  "-i", help="Input file (.json, .csv, .docx)")
    parser.add_argument("--trip-name", "-n", help="Trip name (overrides input file)")
    parser.add_argument("--output", "-o", default=str(DEFAULT_OUT), help="Output directory")
    parser.add_argument("--interactive", "-I", action="store_true", help="Enter locations interactively")
    parser.add_argument("--geocode", action="store_true", help="Geocode missing coordinates")
    parser.add_argument("--open", action="store_true", help="Open import guide in browser after generation")
    args = parser.parse_args()

    print(f"\n{'='*55}")
    print(f"  {AGENT_NAME} v{AGENT_VERSION}")
    print(f"{'='*55}\n")

    # Load locations
    if args.interactive or not args.input:
        trip_name, locations = interactive_input()
    else:
        inp = Path(args.input)
        if not inp.exists():
            log(f"Input file not found: {inp}", "ERROR"); sys.exit(1)
        ext = inp.suffix.lower()
        if ext == ".json":
            trip_name, locations = load_json(inp)
        elif ext == ".csv":
            trip_name, locations = load_csv(inp, args.trip_name)
        elif ext == ".docx":
            trip_name, locations = load_docx(inp, args.trip_name)
        else:
            log(f"Unsupported file type: {ext} (use .json, .csv, .docx)", "ERROR")
            sys.exit(1)

    if args.trip_name:
        trip_name = args.trip_name

    log(f"Trip: {trip_name}")
    log(f"Locations loaded: {len(locations)}")

    # Output dir
    safe_name = trip_name.replace(" ", "_").replace("/", "-")
    out_dir = Path(args.output) / safe_name
    out_dir.mkdir(parents=True, exist_ok=True)
    log(f"Output dir: {out_dir}")

    # Geocode
    api_key  = os.getenv("GOOGLE_MAPS_API_KEY", "")
    provider = os.getenv("GEOCODER_PROVIDER", "nominatim")
    if args.geocode:
        log("Geocoding missing coordinates…")
        geocoded = enrich(locations, api_key, provider)
    else:
        # Still enrich with URLs (no geocoding)
        for i, loc in enumerate(locations):
            loc.setdefault("lat", 0.0)
            loc.setdefault("lng", 0.0)
            loc["maps_url"] = maps_search_url(loc["name"], loc.get("address",""))
            loc["dir_url"]  = maps_dir_url(
                locations[i-1]["name"], locations[i-1].get("address",""),
                loc["name"], loc.get("address","")
            ) if i > 0 else ""
        geocoded = sum(1 for l in locations if l.get("lat") and l.get("lng"))

    # Generate files
    log("\nGenerating output files…")
    csv_path = write_csv(locations, out_dir, safe_name)
    write_kml(locations, out_dir, safe_name)
    write_geojson(locations, out_dir, safe_name)
    write_html(locations, out_dir, safe_name)
    write_import_guide(out_dir, trip_name, str(csv_path))

    # Summary
    no_coords = [l["name"] for l in locations if not l.get("lat") or not l.get("lng")]
    print(f"\n{'='*55}")
    print(f"  DONE — {trip_name}")
    print(f"{'='*55}")
    print(f"  Locations  : {len(locations)}")
    print(f"  Geocoded   : {geocoded}")
    print(f"  Output     : {out_dir}")
    if no_coords:
        print(f"  [WARN] No coordinates: {no_coords}")
    print(f"{'='*55}\n")

    # Open guide
    if args.open:
        import subprocess
        guide = out_dir / "HOW_TO_IMPORT.html"
        subprocess.Popen(f'start "" "{guide}"', shell=True)

if __name__ == "__main__":
    main()
