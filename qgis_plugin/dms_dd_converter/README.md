# DMS-DD Converter (QGIS Plugin)

Convert coordinates between **Degrees-Minutes-Seconds (DMS)**, **Degrees-Decimal-Minutes (DDM)**, and **Decimal Degrees (DD)** inside QGIS using exact arbitrary-precision arithmetic (no floating-point drift).

## Features

- **Dock Panel (recommended for interactive work)**:
  - Open from the **toolbar icon**, **Vector → DMS-DD Converter → Open Dock Panel**, or **View → Panels → DMS-DD Converter**. Docks or floats right beside the QGIS map canvas.
  - Paste free-form coordinates from Excel, reports, or emails, or open `.csv`, `.txt`, `.tsv`, `.dat`, `.xyz`, `.prn`, `.asc`, `.xlsx`, and `.xlsm` files.
  - Auto-detects format (`DMS`, `DDM`, `DD`), delimiters, decimal comma, hemisphere columns (`N/S`, `E/W`), IDs, and coordinate order (`Lat, Lon` vs `Lon, Lat`).
  - Preserves input resolution automatically (`Auto` precision) or lets you set explicit decimals and choose among 7 DMS formatting styles.
  - Flags invalid values (`>= 60` minutes/seconds, out-of-range lat/lon, minus sign conflicts) and warns on duplicate IDs, duplicate positions, or spatial outliers.
  - One-click **Swap lat/lon**, **Copy** (formatted table, `"lat, lon"` pairs, WKT points, CSV), **Add as Layer** (`EPSG:4326` memory layer), and **Zoom to Points**.
- **Processing Algorithms (for attribute tables, Batch Mode & Graphical Modeler)**:
  - **Convert Table to DD**: adds `lat_dd`, `lon_dd`, `parse_status`, and `parse_note` fields to any CSV, XLSX, or vector table.
  - **Plot as Point Layer**: converts coordinate text fields into an `EPSG:4326` point layer, skipping and reporting invalid rows.

## Compatibility

Targets **QGIS 3.34+** (Qt 5) and **QGIS 4.x** (Qt 6) from a single pure-Python codebase with zero external dependencies.
