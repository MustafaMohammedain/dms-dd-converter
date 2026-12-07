# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Processing algorithm: parse coordinate text fields to decimal degree columns."""

from __future__ import annotations

from qgis.core import (
    QgsFeature,
    QgsProcessingAlgorithm,
    QgsProcessingException,
    QgsProcessingParameterEnum,
    QgsProcessingParameterFeatureSink,
    QgsProcessingParameterFeatureSource,
    QgsProcessingParameterField,
    QgsProcessingParameterNumber,
)

from ..core.engine import dd_str
from ..gui.compat import (
    FIELD_DATATYPE_ANY,
    FIELD_DOUBLE,
    FIELD_STRING,
    PARAM_FLAG_ADVANCED,
    PROC_TYPE_INT,
    PROC_TYPE_VECTOR_ANY,
    SINK_FAST_INSERT,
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


class ParseCoordinateFieldsAlgorithm(QgsProcessingAlgorithm):
    """Add exact lat_dd, lon_dd, parse_status, and parse_note fields to a table or layer."""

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
        return ParseCoordinateFieldsAlgorithm()

    def name(self) -> str:
        return "parse_coordinate_fields"

    def displayName(self) -> str:
        return "Convert Table to DD"

    def icon(self):
        return plugin_icon()

    def shortHelpString(self) -> str:
        return (
            "Parses DMS, DDM, or DD coordinate text fields into exact WGS 84 decimal degrees "
            "and appends <b>lat_dd</b>, <b>lon_dd</b>, <b>parse_status</b> (<code>ok</code>, "
            "<code>warn</code>, <code>err</code>), and <b>parse_note</b> fields while keeping "
            "all input attributes and geometry.<br><br>"
            "<b>Two-field mode:</b> Select both Latitude and Longitude fields (and optional N/S or E/W "
            "hemisphere columns under Advanced Parameters).<br>"
            "<b>Combined-field mode:</b> Select a field containing both coordinates in <i>Latitude / "
            "combined field</i> and leave <i>Longitude field</i> empty.<br>"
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
                "Parsed coordinate table",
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
                ("parse_status", FIELD_STRING),
                ("parse_note", FIELD_STRING),
            ],
        )
        sink, dest_id = self.parameterAsSink(
            parameters,
            self.OUTPUT,
            context,
            out_fields,
            source.wkbType(),
            source.sourceCrs(),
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
        counts = {"ok": 0, "warn": 0, "err": 0}
        for idx, feat in enumerate(source.getFeatures()):
            if feedback.isCanceled():
                break
            lat_c, lon_c, status, note, dd_dp, _ = parse_feature_coords(
                feat,
                lat_field,
                lon_field,
                lat_hemi_field,
                lon_hemi_field,
                dec_comma,
                resolved_order,
                dd_dp_override,
            )
            counts[status] += 1

            out_feat = QgsFeature(out_fields)
            if feat.hasGeometry():
                out_feat.setGeometry(feat.geometry())
            if status == "err" or lat_c is None or lon_c is None:
                lat_val = None
                lon_val = None
            else:
                lat_val = float(dd_str(lat_c.v, dd_dp))
                lon_val = float(dd_str(lon_c.v, dd_dp))
            out_feat.setAttributes(list(feat.attributes()) + [lat_val, lon_val, status, note])
            sink.addFeature(out_feat, SINK_FAST_INSERT)

            if total > 0:
                feedback.setProgress(int(100.0 * (idx + 1) / total))

        feedback.pushInfo(
            f"Parsed {counts['ok'] + counts['warn']:,} row(s) "
            f"({counts['warn']:,} warning(s), {counts['err']:,} error(s))."
        )
        return {self.OUTPUT: dest_id}
