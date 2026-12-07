# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Processing algorithm: create an EPSG:4326 point layer from coordinate text fields."""

from __future__ import annotations

from qgis.core import (
    QgsCoordinateReferenceSystem,
    QgsFeature,
    QgsGeometry,
    QgsPointXY,
    QgsProcessingAlgorithm,
    QgsProcessingException,
    QgsProcessingParameterEnum,
    QgsProcessingParameterFeatureSink,
    QgsProcessingParameterFeatureSource,
    QgsProcessingParameterField,
    QgsProcessingParameterNumber,
)

from ..core.engine import dd_str, fmt_dms, to_float
from ..gui.compat import (
    FIELD_DATATYPE_ANY,
    FIELD_DOUBLE,
    FIELD_STRING,
    PARAM_FLAG_ADVANCED,
    PROC_TYPE_INT,
    PROC_TYPE_VECTOR_ANY,
    PROC_TYPE_VECTOR_POINT,
    SINK_FAST_INSERT,
    WKB_POINT,
    plugin_icon,
)
from ._common import (
    DECIMAL_MODE_KEYS,
    DECIMAL_MODE_LABELS,
    ORDER_MODE_KEYS,
    ORDER_MODE_LABELS,
    append_unique_fields,
    parse_feature_coords,
    sample_dataset_settings,
)


class PointsFromCoordinateTextAlgorithm(QgsProcessingAlgorithm):
    """Create an EPSG:4326 point layer from DMS, DDM, or DD text fields."""

    INPUT = "INPUT"
    LAT_FIELD = "LAT_FIELD"
    LON_FIELD = "LON_FIELD"
    LAT_HEMI_FIELD = "LAT_HEMI_FIELD"
    LON_HEMI_FIELD = "LON_HEMI_FIELD"
    DECIMAL_MARK = "DECIMAL_MARK"
    COMBINED_ORDER = "COMBINED_ORDER"
    DD_DECIMALS = "DD_DECIMALS"
    OUTPUT = "OUTPUT"

    def createInstance(self):
        return PointsFromCoordinateTextAlgorithm()

    def name(self) -> str:
        return "points_from_coordinate_text"

    def displayName(self) -> str:
        return "Plot as Point Layer"

    def icon(self):
        return plugin_icon()

    def shortHelpString(self) -> str:
        return (
            "Creates an <b>EPSG:4326</b> point vector layer directly from DMS, DDM, or DD text "
            "fields in any CSV, Excel (.xlsx), or vector attribute table.<br><br>"
            "Outputs include all original attributes plus <b>lat_dd</b>, <b>lon_dd</b>, "
            "<b>lat_dms</b>, <b>lon_dms</b>, <b>parse_status</b>, and <b>parse_note</b>. "
            "Rows that fail to parse are skipped and reported in the Processing log.<br>"
            "<b>Supported examples:</b> <code>29\xb0 58' 45.03\" N</code>, <code>N 27 10 30.00</code>, "
            "<code>40:21:25.00N</code>, <code>20\xb0 40.9770' N</code>, <code>130947.27S</code>, "
            "<code>-22.951933</code>.<br><br>"
            "<i>Tip:</i> For interactive paste-and-convert right beside the map canvas, open the "
            "<b>DMS-DD Converter Dock Panel</b> from the toolbar icon, <b>Vector \u2192 DMS-DD Converter</b>, "
            "or <b>View \u2192 Panels</b>."
        )

    def initAlgorithm(self, config=None) -> None:
        self.addParameter(
            QgsProcessingParameterFeatureSource(
                self.INPUT,
                "Input table or vector layer",
                [PROC_TYPE_VECTOR_ANY],
            )
        )
        self.addParameter(
            QgsProcessingParameterField(
                self.LAT_FIELD,
                "Latitude field (or combined coordinate field)",
                parentLayerParameterName=self.INPUT,
                type=FIELD_DATATYPE_ANY,
            )
        )
        self.addParameter(
            QgsProcessingParameterField(
                self.LON_FIELD,
                "Longitude field (leave empty for one combined field)",
                parentLayerParameterName=self.INPUT,
                type=FIELD_DATATYPE_ANY,
                optional=True,
            )
        )
        self.addParameter(
            QgsProcessingParameterEnum(
                self.DECIMAL_MARK,
                "Decimal mark",
                options=DECIMAL_MODE_LABELS,
                defaultValue=0,
            )
        )

        p_hlat = QgsProcessingParameterField(
            self.LAT_HEMI_FIELD,
            "Latitude hemisphere field (optional N/S column)",
            parentLayerParameterName=self.INPUT,
            type=FIELD_DATATYPE_ANY,
            optional=True,
        )
        p_hlon = QgsProcessingParameterField(
            self.LON_HEMI_FIELD,
            "Longitude hemisphere field (optional E/W column)",
            parentLayerParameterName=self.INPUT,
            type=FIELD_DATATYPE_ANY,
            optional=True,
        )
        p_ord = QgsProcessingParameterEnum(
            self.COMBINED_ORDER,
            "Axis order when combined field has no N/S/E/W",
            options=ORDER_MODE_LABELS,
            defaultValue=0,
        )
        p_dp = QgsProcessingParameterNumber(
            self.DD_DECIMALS,
            "Decimal degrees precision (empty = auto, keeps input resolution)",
            type=PROC_TYPE_INT,
            minValue=0,
            maxValue=10,
            optional=True,
        )
        for p in (p_hlat, p_hlon, p_ord, p_dp):
            if PARAM_FLAG_ADVANCED is not None:
                p.setFlags(p.flags() | PARAM_FLAG_ADVANCED)
            self.addParameter(p)

        self.addParameter(
            QgsProcessingParameterFeatureSink(
                self.OUTPUT,
                "Point layer",
                type=PROC_TYPE_VECTOR_POINT,
            )
        )

    def processAlgorithm(self, parameters, context, feedback):
        source = self.parameterAsSource(parameters, self.INPUT, context)
        if source is None:
            raise QgsProcessingException(self.invalidSourceError(parameters, self.INPUT))

        lat_field = self.parameterAsString(parameters, self.LAT_FIELD, context)
        lon_field = self.parameterAsString(parameters, self.LON_FIELD, context)
        lat_hemi_field = self.parameterAsString(parameters, self.LAT_HEMI_FIELD, context)
        lon_hemi_field = self.parameterAsString(parameters, self.LON_HEMI_FIELD, context)
        dec_mode = DECIMAL_MODE_KEYS[self.parameterAsEnum(parameters, self.DECIMAL_MARK, context)]
        order_mode = ORDER_MODE_KEYS[self.parameterAsEnum(parameters, self.COMBINED_ORDER, context)]

        dd_dp_override = None
        if self.DD_DECIMALS in parameters and parameters[self.DD_DECIMALS] not in (None, ""):
            dd_dp_override = self.parameterAsInt(parameters, self.DD_DECIMALS, context)

        out_fields, _ = append_unique_fields(
            source.fields(),
            [
                ("lat_dd", FIELD_DOUBLE),
                ("lon_dd", FIELD_DOUBLE),
                ("lat_dms", FIELD_STRING),
                ("lon_dms", FIELD_STRING),
                ("parse_status", FIELD_STRING),
                ("parse_note", FIELD_STRING),
            ],
        )
        wgs84 = QgsCoordinateReferenceSystem("EPSG:4326")
        sink, dest_id = self.parameterAsSink(
            parameters,
            self.OUTPUT,
            context,
            out_fields,
            WKB_POINT,
            wgs84,
        )
        if sink is None:
            raise QgsProcessingException(self.invalidSinkError(parameters, self.OUTPUT))

        dec_comma, resolved_order = sample_dataset_settings(
            source,
            lat_field,
            lon_field,
            dec_mode,
            order_mode,
            lat_hemi_field=lat_hemi_field,
            lon_hemi_field=lon_hemi_field,
        )

        total = source.featureCount()
        created = 0
        warned = 0
        skipped = 0
        for idx, feat in enumerate(source.getFeatures()):
            if feedback.isCanceled():
                break
            lat_c, lon_c, status, note, dd_dp, sec_dp = parse_feature_coords(
                feat,
                lat_field,
                lon_field,
                lat_hemi_field,
                lon_hemi_field,
                dec_comma,
                resolved_order,
                dd_dp_override,
            )
            if status == "err" or lat_c is None or lon_c is None:
                skipped += 1
                if skipped <= 10:
                    feedback.pushWarning(f"Skipped feature {feat.id()}: {note}")
                elif skipped == 11:
                    feedback.pushWarning("Additional skipped rows omitted from log.")
            else:
                if status == "warn":
                    warned += 1
                out_feat = QgsFeature(out_fields)
                out_feat.setGeometry(
                    QgsGeometry.fromPointXY(QgsPointXY(to_float(lon_c.v), to_float(lat_c.v)))
                )
                out_feat.setAttributes(
                    list(feat.attributes())
                    + [
                        float(dd_str(lat_c.v, dd_dp)),
                        float(dd_str(lon_c.v, dd_dp)),
                        fmt_dms(lat_c.v, "lat", sec_dp, "sym"),
                        fmt_dms(lon_c.v, "lon", sec_dp, "sym"),
                        status,
                        note,
                    ]
                )
                sink.addFeature(out_feat, SINK_FAST_INSERT)
                created += 1

            if total > 0:
                feedback.setProgress(int(100.0 * (idx + 1) / total))

        feedback.pushInfo(
            f"Created {created:,} point(s) in EPSG:4326 ({warned:,} warning(s), {skipped:,} skipped)."
        )
        return {self.OUTPUT: dest_id}
