<p align="center">
  <img src="icon.svg" alt="DMS-DD Converter" width="84" height="84">
</p>

<h1 align="center">DMS-DD Converter</h1>

<p align="center">
  Convert coordinates between <strong>Degrees-Minutes-Seconds (DMS)</strong>, <strong>Degrees-Decimal-Minutes (DDM)</strong>, and <strong>Decimal Degrees (DD)</strong> with exact decimal arithmetic, live map preview, and zero external dependencies.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3%20(Stdlib%20Only)-3776ab?logo=python&logoColor=white" alt="Python 3 Standard Library Only">
  <img src="https://img.shields.io/badge/Dependencies-Zero-2563eb" alt="Zero external dependencies">
  <img src="https://img.shields.io/badge/Platform-Windows-0078d4" alt="Windows">
  <img src="https://img.shields.io/badge/License-MIT-green" alt="MIT License">
</p>

---

**DMS-DD Converter** is a self-contained, single-file desktop application (`DMS-DD Converter.pyw`) built for surveyors, GIS analysts, and engineers. It runs completely offline using Python's standard library — nothing to `pip install`.

## Features

- **Exact decimal arithmetic:** Conversions use Python's `Decimal` / exact fixed-point math — no floating-point rounding drift.
- **Flexible input:** Paste directly from Excel, reports, or emails (`Ctrl+V` anywhere in the window), drag-and-drop files onto the app or `.pyw` launcher, or open `.csv`, `.txt`, `.tsv`, `.dat`, `.xyz`, `.prn`, `.asc`, `.xlsx`, and `.xlsm` files (reads the first sheet).
- **Automatic detection & inspection:** Auto-detects coordinate formats, decimal marks (dot or comma), ID columns, and order (`Lat, Lon` or `Lon, Lat`), with one-click lat/lon swap and step-by-step math inspection for any row.
- **Rich output formatting:** Convert to **DD**, **DMS**, **DDM**, or **DD + DMS** side by side with configurable decimal precision and 7 DMS output styles (`22° 07' 55.69" N`, Unicode primes `′ ″`, compact, space, colon, prefix hemisphere, or signed).
- **GIS-ready exports & quick copy:**
  - Save as **CSV** (Excel-ready), **KML** (Google Earth), **GeoJSON** (QGIS / ArcGIS), or **TXT**.
  - Copy formatted table (`Ctrl+Shift+C`), `"lat, lon"` pairs (Google Maps/Earth search), **KML**, or **WKT** points.
- **Interactive map view:** Built-in offline world outline map with optional Streets (OpenStreetMap) and Satellite (Esri World Imagery) backgrounds, plus Auto / Light / Dark themes.

## Requirements

- **Windows** with **Python 3** (standard library only — no `pip install` needed).
- **Microsoft Edge** or **Google Chrome** for the standalone app window (falls back automatically to your default browser).

## How to Run

1. Download or clone the repository.
2. Double-click **`DMS-DD Converter.pyw`** (or drag-and-drop a coordinate file directly onto it).

The app starts a lightweight local server on `127.0.0.1` and shuts itself down automatically a few seconds after the window closes. Everything works offline except the optional online map basemaps.

Preferences and window geometry are stored in `%APPDATA%\DMS_DD_Converter\settings.json`.

### Keyboard Shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl+V` | Paste coordinates from clipboard anywhere in the window |
| `Ctrl+O` | Open a CSV, TXT, or Excel file |
| `Ctrl+S` | Save converted results as CSV |
| `Ctrl+Shift+C` | Copy converted output table |
| `Esc` | Close open menus or exit fullscreen map |

## Project Layout

```text
DMS-DD Converter/
├── DMS-DD Converter.pyw     # Single-file offline desktop app (embedded UI, fonts & world outline)
├── icon.svg                 # Vector app logo
├── DMS-DD Converter.ico     # Multi-resolution Windows icon (16–256 px)
├── README.md
├── LICENSE                  # MIT License
└── THIRD-PARTY-NOTICES.md   # Embedded font and map dataset notices
```

## Credits

- **Fonts:** Outfit and Geist Mono (SIL Open Font License), embedded for offline use.
- **Country outlines:** Natural Earth (public domain) via `world-atlas` 2.0.2 (ISC license, Mike Bostock).
- **Optional map basemaps:** OpenStreetMap contributors; Esri World Imagery.

## License

Code is released under the [MIT License](LICENSE). Embedded fonts and map data retain their respective licenses listed in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
