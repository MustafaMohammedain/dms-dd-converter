# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Main QGIS plugin controller registering the Dock Panel and Processing provider."""

from __future__ import annotations

import contextlib

from qgis.core import QgsApplication

from .core import APP_NAME, PROVIDER_ID
from .gui.compat import DOCK_RIGHT, QAction, plugin_icon
from .gui.dock import DmsDdConverterDockWidget
from .processing.provider import DmsDdConverterProvider


class DmsDdConverterPlugin:
    """QGIS plugin controller for DMS-DD Converter."""

    def __init__(self, iface):
        self.iface = iface
        self.actions: list[QAction] = []
        self.dock_action: QAction | None = None
        self.parse_action: QAction | None = None
        self.points_action: QAction | None = None
        self.dock: DmsDdConverterDockWidget | None = None
        self.provider: DmsDdConverterProvider | None = None

    def initProcessing(self) -> None:
        self.provider = DmsDdConverterProvider()
        QgsApplication.processingRegistry().addProvider(self.provider)

    def initGui(self) -> None:
        self.initProcessing()
        win = self.iface.mainWindow()

        self.dock_action = QAction(plugin_icon(), "Open Dock Panel", win)
        self.dock_action.setCheckable(True)
        self.dock_action.setToolTip("DMS-DD Converter Dock Panel (also in View -> Panels)")
        self.dock_action.setStatusTip("Open or hide the DMS-DD Converter dock panel")
        self.dock_action.triggered.connect(self.toggle_dock)

        self.parse_action = QAction(plugin_icon(), "Convert Table to DD...", win)
        self.parse_action.setToolTip("Batch/Modeler algorithm: append lat_dd and lon_dd fields to a layer or table")
        self.parse_action.triggered.connect(lambda: self._open_algorithm("parse_coordinate_fields"))

        self.points_action = QAction(plugin_icon(), "Plot as Point Layer...", win)
        self.points_action.setToolTip("Batch/Modeler algorithm: create an EPSG:4326 point layer from text fields")
        self.points_action.triggered.connect(lambda: self._open_algorithm("points_from_coordinate_text"))

        self.actions = [self.dock_action, self.parse_action, self.points_action]
        self.iface.addToolBarIcon(self.dock_action)
        for act in self.actions:
            self.iface.addPluginToVectorMenu(APP_NAME, act)

        # Register the dock eagerly so "DMS-DD Converter" appears immediately in View -> Panels
        dock = self._ensure_dock()
        dock.setVisible(False)

    def _ensure_dock(self) -> DmsDdConverterDockWidget:
        if self.dock is None:
            self.dock = DmsDdConverterDockWidget(self.iface, self.iface.mainWindow())
            if self.dock_action is not None:
                self.dock.visibilityChanged.connect(self.dock_action.setChecked)
            self.iface.addDockWidget(DOCK_RIGHT, self.dock)
        return self.dock

    def toggle_dock(self, checked=None) -> None:
        dock = self._ensure_dock()
        show = (not dock.isVisible()) if checked is None else bool(checked)
        dock.setVisible(show)
        if show:
            dock.raise_()

    def _open_algorithm(self, alg_name: str) -> None:
        import processing

        processing.execAlgorithmDialog(f"{PROVIDER_ID}:{alg_name}", {})

    def unload(self) -> None:
        if self.dock is not None:
            self.dock.cleanup()
            with contextlib.suppress(RuntimeError):
                self.iface.removeDockWidget(self.dock)
                self.dock.deleteLater()
            self.dock = None

        if self.dock_action is not None:
            self.iface.removeToolBarIcon(self.dock_action)
        for act in self.actions:
            self.iface.removePluginVectorMenu(APP_NAME, act)
            with contextlib.suppress(RuntimeError):
                act.deleteLater()
        self.actions = []
        self.dock_action = None
        self.parse_action = None
        self.points_action = None

        if self.provider is not None:
            QgsApplication.processingRegistry().removeProvider(self.provider)
            self.provider = None
