# DMS-DD Converter

Converts coordinates between degrees-minutes-seconds (DMS), degrees-decimal-minutes (DDM) and decimal degrees (DD).

## Features

- Paste from Excel, reports or e-mails, or open a CSV, TXT or XLSX file (first sheet)
- Exact decimal arithmetic for conversions
- Save results as CSV, KML (Google Earth) or GeoJSON (QGIS / ArcGIS)
- Map view, with optional Streets and Satellite backgrounds

## Requirements

- Windows with Python 3 (standard library only, nothing to `pip install`)
- Microsoft Edge or Google Chrome for the app window (otherwise the default browser opens)

## How to run

Double-click `DMS-DD Converter.pyw`. You can also drop a coordinate file onto it.

The app runs a small local server on `127.0.0.1` and works offline. Only the optional map backgrounds need internet.

Settings are saved in `%APPDATA%\DMS_DD_Converter\settings.json`.

## Credits

- Fonts: Outfit and Geist Mono (SIL Open Font License)
- Country outlines: Natural Earth (public domain) via world-atlas 2.0.2 (ISC licence, Mike Bostock)
- Map backgrounds: OpenStreetMap contributors; Esri World Imagery

## License

The code is released under the [MIT License](LICENSE). Embedded fonts and map data keep their own licenses, listed in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
