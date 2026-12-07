# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""QGIS Processing provider for DMS-DD Converter."""

from __future__ import annotations

from qgis.core import QgsProcessingProvider

from ..core import APP_NAME, PROVIDER_ID, __version__
from ..gui.compat import plugin_icon
from .alg_parse_fields import ParseCoordinateFieldsAlgorithm
from .alg_points_from_text import PointsFromCoordinateTextAlgorithm


class DmsDdConverterProvider(QgsProcessingProvider):
    """Registers DMS-DD Converter algorithms in the QGIS Processing Toolbox."""

    def id(self) -> str:
        return PROVIDER_ID

    def name(self) -> str:
        return APP_NAME

    def longName(self) -> str:
        return f"{APP_NAME} ({__version__})"

    def icon(self):
        ic = plugin_icon()
        return ic if not ic.isNull() else super().icon()

    def loadAlgorithms(self) -> None:
        self.addAlgorithm(ParseCoordinateFieldsAlgorithm())
        self.addAlgorithm(PointsFromCoordinateTextAlgorithm())
