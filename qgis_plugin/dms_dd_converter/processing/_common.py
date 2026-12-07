# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Shared helpers for DMS-DD Converter Processing algorithms."""

from __future__ import annotations

import math
from typing import Any, Optional

from qgis.core import NULL, QgsFeatureRequest, QgsFields, QgsProcessingException

from ..core.engine import (
    Coord,
    convert,
    detect_dec_comma,
    parse_combined_coordinate,
    parse_single_coordinate,
    to_float,
)
from ..core.readers import num_text
from ..gui.compat import make_field

DECIMAL_MODE_KEYS = ("auto", "dot", "comma")
DECIMAL_MODE_LABELS = [
    "Auto-detect",
    "Dot (22.5)",
    "Comma (22,5)",
]

ORDER_MODE_KEYS = ("auto", "latlon", "lonlat")
ORDER_MODE_LABELS = [
    "Auto-detect (values > 90\xb0 mean Lon, Lat)",
    "Latitude, Longitude",
    "Longitude, Latitude",
]


def cell_to_text(val: Any) -> str:
    """Convert a QGIS attribute value to a clean string without NULL or float artifacts."""
    if val is None or val == NULL:
        return ""
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        return num_text(repr(val))
    return str(val)


def sample_dataset_settings(
    source,
    lat_field: str,
    lon_field: str,
    dec_mode: str,
    order_mode: str,
    sample_limit: int = 300,
    lat_hemi_field: str = "",
    lon_hemi_field: str = "",
) -> tuple[bool, str]:
    """Sample up to 300 rows to infer decimal comma and combined-field axis order."""
    src_fields = source.fields()
    if src_fields.lookupField(lat_field) < 0:
        avail = ", ".join(f.name() for f in src_fields)
        raise QgsProcessingException(f"Latitude field '{lat_field}' not found. Available fields: {avail}")
    if lon_field and src_fields.lookupField(lon_field) < 0:
        avail = ", ".join(f.name() for f in src_fields)
        raise QgsProcessingException(f"Longitude field '{lon_field}' not found. Available fields: {avail}")
    if lat_hemi_field and src_fields.lookupField(lat_hemi_field) < 0:
        raise QgsProcessingException(f"Latitude hemisphere field '{lat_hemi_field}' not found.")
    if lon_hemi_field and src_fields.lookupField(lon_hemi_field) < 0:
        raise QgsProcessingException(f"Longitude hemisphere field '{lon_hemi_field}' not found.")

    req = QgsFeatureRequest().setLimit(sample_limit)
    cols = [lat_field] + ([lon_field] if lon_field else [])
    req.setSubsetOfAttributes(cols, src_fields)

    texts: list[str] = []
    for feat in source.getFeatures(req):
        if lon_field:
            a = cell_to_text(feat[lat_field]).strip()
            b = cell_to_text(feat[lon_field]).strip()
            if a or b:
                texts.append(f"{a}\t{b}")
        else:
            t = cell_to_text(feat[lat_field]).strip()
            if t:
                texts.append(t)

    joined = "\n".join(texts)
    dec_comma = detect_dec_comma(joined, dec_mode)

    resolved_order = order_mode
    if not lon_field and order_mode == "auto":
        dec_opt = "comma" if dec_comma else "dot"
        a_over = 0
        b_over = 0
        for line in texts:
            res = convert(line, {"decimal": dec_opt, "idMode": "none", "order": "latlon"})
            for r in res.rows:
                if r.coords and len(r.coords) == 2 and not r.coords[0].axis and not r.coords[1].axis:
                    if abs(to_float(r.coords[0].v)) > 90:
                        a_over += 1
                    if abs(to_float(r.coords[1].v)) > 90:
                        b_over += 1
        resolved_order = "lonlat" if (a_over > 0 and b_over == 0) else "latlon"
    elif resolved_order == "auto":
        resolved_order = "latlon"

    return dec_comma, resolved_order


def _auto_precision(coords: list[Coord]) -> tuple[int, int]:
    req_dd = 0
    req_sec = 0
    for c in coords:
        d = c.dec
        dd = (d + 4) if c.kind == "DMS" else ((d + 2) if c.kind == "DDM" else d)
        sec = d if c.kind == "DMS" else ((d - 1) if c.kind == "DDM" else (d - 3))
        req_dd = max(req_dd, dd)
        req_sec = max(req_sec, sec)
    return min(10, max(6, req_dd)), min(8, max(2, req_sec))


def parse_feature_coords(
    feat,
    lat_field: str,
    lon_field: str,
    lat_hemi_field: str,
    lon_hemi_field: str,
    dec_comma: bool,
    order: str,
    dd_dp_override: Optional[int],
) -> tuple[Optional[Coord], Optional[Coord], str, str, int, int]:
    """Parse coordinate field(s) on one feature and return coords, status, note, and precision."""
    if lon_field:
        lat_txt = cell_to_text(feat[lat_field])
        lon_txt = cell_to_text(feat[lon_field])
        h_lat = cell_to_text(feat[lat_hemi_field]) if lat_hemi_field else None
        h_lon = cell_to_text(feat[lon_hemi_field]) if lon_hemi_field else None
        lat_c, lat_errs, lat_notes = parse_single_coordinate(
            lat_txt, axis="lat", hemi_hint=h_lat, dec_comma=dec_comma
        )
        lon_c, lon_errs, lon_notes = parse_single_coordinate(
            lon_txt, axis="lon", hemi_hint=h_lon, dec_comma=dec_comma
        )
        errs = lat_errs + lon_errs
        notes = lat_notes + lon_notes
    else:
        txt = cell_to_text(feat[lat_field])
        dec_opt = "comma" if dec_comma else "dot"
        lat_c, lon_c, errs, notes = parse_combined_coordinate(txt, decimal=dec_opt, order=order)

    if errs or lat_c is None or lon_c is None:
        status = "err"
        note = "; ".join(errs) if errs else "Could not parse coordinate"
        return lat_c, lon_c, status, note, 6, 2

    auto_dd, auto_sec = _auto_precision([lat_c, lon_c])
    dd_dp = auto_dd if dd_dp_override is None else dd_dp_override
    if notes:
        return lat_c, lon_c, "warn", "; ".join(notes), dd_dp, auto_sec
    return lat_c, lon_c, "ok", "", dd_dp, auto_sec


def append_unique_fields(base_fields: QgsFields, new_specs: list[tuple[str, Any]]) -> tuple[QgsFields, list[str]]:
    """Return a copy of base_fields with non-colliding new fields appended."""
    out = QgsFields(base_fields)
    used = {f.name().lower() for f in out}
    actual_names: list[str] = []
    for desired, ftype in new_specs:
        cand = desired
        idx = 2
        while cand.lower() in used:
            cand = f"{desired}_{idx}"
            idx += 1
        used.add(cand.lower())
        out.append(make_field(cand, ftype))
        actual_names.append(cand)
    return out, actual_names
