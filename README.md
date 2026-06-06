# Maps Location Agent

<p align="center">
  <img src="icon.svg" width="120" alt="Maps Location Agent"/>
</p>

<p align="center">
  <b>Convert any trip itinerary into Google My Maps import files — in seconds.</b><br/>
  Supports JSON · CSV · DOCX · Interactive mode
</p>

---

## What it does

Give it a list of locations → it generates:

| File | Use |
|------|-----|
| `*_locations.csv` | Import into Google My Maps |
| `*_locations.kml` | Import into Google Earth / My Maps |
| `*_locations.geojson` | Use in Leaflet, Mapbox, QGIS |
| `*_google_maps_links.html` | Tap-to-open links on phone |
| `HOW_TO_IMPORT.html` | Visual 4-click import guide |

---

## Quick start

```bash
pip install -r requirements.txt

# From a JSON file
python maps_agent.py --input examples/serbia_trip_2026.json --open

# From a CSV
python maps_agent.py --input my_trip.csv --trip-name "Paris 2026"

# Interactive mode (type locations manually)
python maps_agent.py --interactive

# With geocoding (fills in missing lat/lng via Nominatim)
python maps_agent.py --input examples/template.json --geocode
```

---

## Input format (JSON)

```json
{
  "trip_name": "My Trip 2026",
  "locations": [
    {
      "name": "Eiffel Tower",
      "name_he": "מגדל אייפל",
      "category": "Attraction",
      "day": 1,
      "day_label": "Day 1 - Paris",
      "address": "Champ de Mars, Paris, France",
      "lat": 48.8584,
      "lng": 2.2945,
      "notes_en": "Book tickets in advance"
    }
  ]
}
```

**Categories** (controls map icon):
`Airport` · `Hotel` · `City` · `Attraction` · `Nature` · `Waterfall` · `Viewpoint` · `Village` · `Restaurant` · `Museum` · `Beach` · `Mountain` · `Place`

---

## How to import into Google My Maps (4 clicks)

1. Go to [google.com/maps/d](https://www.google.com/maps/d/) → **Create a new map**
2. Click **Import** in the left layer panel
3. Upload the generated `*_locations.csv`
   - Location column → **Address**
   - Title column → **Name**
4. Click **Finish** ✅

### On your phone
Google Maps → Profile photo → **Saved** → **Maps** → your trip name

---

## Options

| Flag | Description |
|------|-------------|
| `--input FILE` | Input file (.json / .csv / .docx) |
| `--trip-name NAME` | Override trip name |
| `--output DIR` | Output directory (default: `./output/`) |
| `--geocode` | Fill missing coordinates via Nominatim/Google |
| `--interactive` | Enter locations manually via CLI |
| `--open` | Open the import guide in browser after generation |

---

## Environment variables

Copy `.env.example` → `.env`:

```env
GOOGLE_MAPS_API_KEY=       # Optional — Nominatim is used if empty
GEOCODER_PROVIDER=nominatim
```

---

## Examples included

| File | Trip |
|------|------|
| `examples/serbia_trip_2026.json` | Serbia 5-day road trip (22 locations) |
| `examples/template.json` | Blank template to fill in |

---

## Version history

| Version | Notes |
|---------|-------|
| 1.0.0 | Initial release — Serbia Trip 2026 |

---

<p align="center">
  Made with ❤️ · <a href="https://github.com/Eranl1975">Eranl1975</a>
</p>
