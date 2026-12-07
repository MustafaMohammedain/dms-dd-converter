# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""QGIS plugin entry point (required by QGIS Plugin Manager)."""


def classFactory(iface):
    from .plugin import DmsDdConverterPlugin

    return DmsDdConverterPlugin(iface)
