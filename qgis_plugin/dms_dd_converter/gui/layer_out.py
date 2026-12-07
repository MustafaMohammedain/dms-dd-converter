# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Convert parsed engine results into an EPSG:4326 QGIS memory layer and zoom canvas."""

from __future__ import annotations

from typing import Optional

from qgis.core import (
    QgsCoordinateReferenceSystem,
    QgsCoordinateTransform,
    QgsFeature,
    QgsFields,
    QgsGeometry,
    QgsPointXY,
    QgsProject,
    QgsRectangle,
    QgsVectorLayer,
)

from ..core.engine import ConvertResult, dd_str, fmt_dms, good_pairs, resolve_dp, to_float
from .compat import FIELD_DOUBLE, FIELD_INT, FIELD_STRING, make_field


def _unique_field_name(base: str, used: set[str]) -> str:
    clean = base.strip() or "extra"
    cand = clean
    idx = 2
    while cand.lower() in used:
        cand = f"{clean}_{idx}"
        idx += 1
    used.add(cand.lower())
    return cand


def build_memory_layer(
    result: ConvertResult,
    opts: Optional[dict] = None,
    layer_name: str = "Converted Coordinates",
) -> tuple[Optional[QgsVectorLayer], int]:
    """Create an EPSG:4326 Point memory layer from valid coordinate pairs."""
    pairs = good_pairs(result)
    if not pairs:
        return None, 0

    dp = resolve_dp(result, opts)
    layer = QgsVectorLayer("Point?crs=EPSG:4326", layer_name, "memory")
    provider = layer.dataProvider()

    fields = QgsFields()
    used_names: set[str] = set()
    base_defs = (
        ("id", FIELD_STRING),
        ("line", FIELD_INT),
        ("lat_dd", FIELD_DOUBLE),
        ("lon_dd", FIELD_DOUBLE),
        ("lat_dms", FIELD_STRING),
        ("lon_dms", FIELD_STRING),
    )
    for fname, ftype in base_defs:
        used_names.add(fname.lower())
        fields.append(make_field(fname, ftype))

    extra_mapping: list[tuple[int, str]] = []
    for ec in result.info.extra_cols:
        col_name = _unique_field_name(ec.name, used_names)
        fields.append(make_field(col_name, FIELD_STRING))
        extra_mapping.append((ec.idx, col_name))

    provider.addAttributes(list(fields))
    layer.updateFields()

    features: list[QgsFeature] = []
    layer_fields = layer.fields()
    for r in pairs:
        if r.lat is None or r.lon is None:
            continue
        lat_val = to_float(r.lat.v)
        lon_val = to_float(r.lon.v)
        feat = QgsFeature(layer_fields)
        feat.setGeometry(QgsGeometry.fromPointXY(QgsPointXY(lon_val, lat_val)))
        attrs = [
            r.id or None,
            int(r.line),
            float(dd_str(r.lat.v, dp["DD"])),
            float(dd_str(r.lon.v, dp["DD"])),
            fmt_dms(r.lat.v, "lat", dp["DMS"], "sym"),
            fmt_dms(r.lon.v, "lon", dp["DMS"], "sym"),
        ]
        for idx, _ in extra_mapping:
            ex = next((x for x in r.extras if x.idx == idx), None)
            attrs.append(ex.text if ex is not None else None)
        feat.setAttributes(attrs)
        features.append(feat)

    provider.addFeatures(features)
    layer.updateExtents()
    return layer, len(features)


def zoom_to_points(
    iface,
    result: Optional[ConvertResult],
    layer: Optional[QgsVectorLayer] = None,
) -> bool:
    """Zoom the QGIS map canvas to the converted points extent (reprojected to canvas CRS)."""
    if iface is None:
        return False
    canvas = iface.mapCanvas()
    if canvas is None:
        return False

    rect: Optional[QgsRectangle] = None
    src_crs = QgsCoordinateReferenceSystem("EPSG:4326")
    if layer is not None and layer.isValid() and layer.featureCount() > 0:
        rect = layer.extent()
        src_crs = layer.crs()
    elif result is not None:
        pairs = good_pairs(result)
        if not pairs:
            return False
        lons = [to_float(r.lon.v) for r in pairs if r.lon is not None]
        lats = [to_float(r.lat.v) for r in pairs if r.lat is not None]
        rect = QgsRectangle(min(lons), min(lats), max(lons), max(lats))

    if rect is None or rect.isNull():
        return False

    if rect.width() < 1e-6 and rect.height() < 1e-6:
        pad = 0.002 if src_crs.isGeographic() else 200.0
        rect = QgsRectangle(
            rect.xMinimum() - pad,
            rect.yMinimum() - pad,
            rect.xMaximum() + pad,
            rect.yMaximum() + pad,
        )

    dst_crs = canvas.mapSettings().destinationCrs()
    if dst_crs.isValid() and src_crs != dst_crs:
        xform = QgsCoordinateTransform(src_crs, dst_crs, QgsProject.instance())
        rect = xform.transformBoundingBox(rect)

    rect.scale(1.15)
    canvas.setExtent(rect)
    canvas.refresh()
    return True
