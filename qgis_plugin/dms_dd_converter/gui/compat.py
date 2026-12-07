# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Compatibility shims for QGIS 3.34+ (Qt5) and QGIS 4.x (Qt6) via qgis.PyQt."""

from __future__ import annotations

import os

from qgis.core import (
    Qgis,
    QgsFeatureSink,
    QgsField,
    QgsMessageLog,
    QgsProcessing,
    QgsProcessingParameterDefinition,
    QgsProcessingParameterField,
    QgsProcessingParameterNumber,
    QgsTask,
    QgsWkbTypes,
)
from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtGui import QIcon
from qgis.PyQt.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QHeaderView,
    QPlainTextEdit,
    QToolButton,
)

try:
    from qgis.PyQt.QtGui import QAction
except ImportError:  # Qt5
    from qgis.PyQt.QtWidgets import QAction

from ..core import APP_NAME

_PLUGIN_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def plugin_icon() -> QIcon:
    """Return the plugin QIcon (prefers SVG for crisp scaling, falls back to PNG)."""
    for fname in ("icon.svg", "icon.png"):
        path = os.path.join(_PLUGIN_DIR, fname)
        if os.path.isfile(path):
            return QIcon(path)
    return QIcon()


def _qgis_enum(group_name: str, member_name: str, legacy_owner, legacy_name: str):
    group = getattr(Qgis, group_name, None)
    if group is not None and hasattr(group, member_name):
        return getattr(group, member_name)
    return getattr(legacy_owner, legacy_name)


def _scoped_enum(owner, enum_name: str, member_name: str, legacy_name: str | None = None):
    enum_cls = getattr(owner, enum_name, None)
    if enum_cls is not None and hasattr(enum_cls, member_name):
        return getattr(enum_cls, member_name)
    return getattr(owner, legacy_name or member_name)


# QGIS message & geometry enums
MSG_INFO = _qgis_enum("MessageLevel", "Info", Qgis, "Info")
MSG_WARNING = _qgis_enum("MessageLevel", "Warning", Qgis, "Warning")
MSG_SUCCESS = _qgis_enum("MessageLevel", "Success", Qgis, "Success")
MSG_CRITICAL = _qgis_enum("MessageLevel", "Critical", Qgis, "Critical")

WKB_POINT = _qgis_enum("WkbType", "Point", QgsWkbTypes, "Point")
WKB_NO_GEOMETRY = _qgis_enum("WkbType", "NoGeometry", QgsWkbTypes, "NoGeometry")

SINK_FAST_INSERT = _scoped_enum(QgsFeatureSink, "Flag", "FastInsert")

# Qt dock, alignment, table, widget enums
DOCK_LEFT = _scoped_enum(Qt, "DockWidgetArea", "LeftDockWidgetArea")
DOCK_RIGHT = _scoped_enum(Qt, "DockWidgetArea", "RightDockWidgetArea")
ALIGN_LEFT = _scoped_enum(Qt, "AlignmentFlag", "AlignLeft")
ALIGN_RIGHT = _scoped_enum(Qt, "AlignmentFlag", "AlignRight")
ALIGN_CENTER = _scoped_enum(Qt, "AlignmentFlag", "AlignCenter")
ALIGN_VCENTER = _scoped_enum(Qt, "AlignmentFlag", "AlignVCenter")
USER_ROLE = _scoped_enum(Qt, "ItemDataRole", "UserRole")
ORIENT_HORIZONTAL = _scoped_enum(Qt, "Orientation", "Horizontal")
ORIENT_VERTICAL = _scoped_enum(Qt, "Orientation", "Vertical")

SELECT_ROWS = _scoped_enum(QAbstractItemView, "SelectionBehavior", "SelectRows")
SINGLE_SELECTION = _scoped_enum(QAbstractItemView, "SelectionMode", "SingleSelection")
NO_EDIT_TRIGGERS = _scoped_enum(QAbstractItemView, "EditTrigger", "NoEditTriggers")
HEADER_RESIZE_CONTENTS = _scoped_enum(QHeaderView, "ResizeMode", "ResizeToContents")
HEADER_STRETCH = _scoped_enum(QHeaderView, "ResizeMode", "Stretch")
HEADER_INTERACTIVE = _scoped_enum(QHeaderView, "ResizeMode", "Interactive")
WRAP_NONE = _scoped_enum(QPlainTextEdit, "LineWrapMode", "NoWrap")
TOOLBTN_MENU_POPUP = _scoped_enum(QToolButton, "ToolButtonPopupMode", "MenuButtonPopup")
FRAME_HLINE = _scoped_enum(QFrame, "Shape", "HLine")
FRAME_SUNKEN = _scoped_enum(QFrame, "Shadow", "Sunken")

TASK_CAN_CANCEL = _scoped_enum(QgsTask, "Flag", "CanCancel")

# Processing parameter enums
PARAM_FLAG_ADVANCED = _scoped_enum(QgsProcessingParameterDefinition, "Flag", "FlagAdvanced")
PROC_TYPE_INT = _scoped_enum(QgsProcessingParameterNumber, "Type", "Integer")
PROC_TYPE_VECTOR_ANY = _scoped_enum(QgsProcessing, "SourceType", "TypeVector")
PROC_TYPE_VECTOR_POINT = _scoped_enum(QgsProcessing, "SourceType", "TypeVectorPoint")
FIELD_DATATYPE_ANY = _scoped_enum(QgsProcessingParameterField, "DataType", "Any")

# Attribute field types: QMetaType on QGIS 3.38+ / QGIS 4, QVariant fallback on 3.34-3.37
if getattr(Qgis, "QGIS_VERSION_INT", 0) >= 33800:
    from qgis.PyQt.QtCore import QMetaType

    FIELD_INT = QMetaType.Type.Int
    FIELD_DOUBLE = QMetaType.Type.Double
    FIELD_STRING = QMetaType.Type.QString
else:
    try:
        from qgis.PyQt.QtCore import QVariant

        FIELD_INT = QVariant.Int
        FIELD_DOUBLE = QVariant.Double
        FIELD_STRING = QVariant.String
    except (ImportError, AttributeError):
        from qgis.PyQt.QtCore import QMetaType

        FIELD_INT = QMetaType.Type.Int
        FIELD_DOUBLE = QMetaType.Type.Double
        FIELD_STRING = QMetaType.Type.QString


def make_field(name: str, field_type) -> QgsField:
    """Create a QgsField compatible with both QGIS 3.34+ and QGIS 4."""
    return QgsField(name, field_type)


def log_message(text: str, level=None) -> None:
    """Write a message to the QGIS Log Messages panel (thread-safe)."""
    QgsMessageLog.logMessage(str(text), APP_NAME, MSG_INFO if level is None else level)
