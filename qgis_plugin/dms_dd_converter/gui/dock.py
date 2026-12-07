# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Native QGIS Dock Panel for interactive coordinate conversion."""

from __future__ import annotations

import json
import os
from typing import Any, Optional

from qgis.core import QgsApplication, QgsProject, QgsSettings, QgsTask
from qgis.gui import QgsCollapsibleGroupBox, QgsDockWidget
from qgis.PyQt.QtCore import QTimer, pyqtSignal
from qgis.PyQt.QtGui import QColor, QFont
from qgis.PyQt.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QMenu,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from ..core import APP_NAME
from ..core.engine import (
    EXAMPLE_TEXT,
    ConvertResult,
    TableResult,
    build_table,
    convert,
    dd_str,
    good_pairs,
    ground_resolution,
    resolve_dp,
    resolve_formats,
    to_csv,
    to_text,
)
from ..core.readers import read_any
from .compat import (
    ALIGN_LEFT,
    ALIGN_RIGHT,
    HEADER_INTERACTIVE,
    HEADER_RESIZE_CONTENTS,
    MSG_INFO,
    MSG_SUCCESS,
    MSG_WARNING,
    NO_EDIT_TRIGGERS,
    ORIENT_VERTICAL,
    QAction,
    SELECT_ROWS,
    SINGLE_SELECTION,
    TASK_CAN_CANCEL,
    TOOLBTN_MENU_POPUP,
    WRAP_NONE,
    log_message,
    plugin_icon,
)
from .layer_out import build_memory_layer, zoom_to_points

_SETTINGS_PREFIX = "dms_dd_converter/"
_DELIM_NAMES = {"\t": "tab", ",": "comma", ";": "semicolon", "|": "pipe", " ": "space"}
_STYLE_ITEMS = (
    ("sym", '22\xb0 07\' 55.69" N'),
    ("unicode", "22\xb0 07\u2032 55.69\u2033 N"),
    ("compact", '22\xb007\'55.69"N'),
    ("space", "22 07 55.69 N"),
    ("colon", "22:07:55.69 N"),
    ("prefix", 'N 22\xb0 07\' 55.69"'),
    ("signed", '-22\xb0 07\' 55.69" (signed)'),
)
_DEFAULT_OPTS: dict[str, Any] = {
    "format": "auto",
    "ddDp": "auto",
    "secDp": "auto",
    "minDp": "auto",
    "style": "sym",
    "order": "latlon",
    "delim": "match",
    "header": "match",
    "id": True,
    "source": False,
    "extras": True,
    "decimal": "auto",
    "idMode": "auto",
    "inOrder": "auto",
}
_ASYNC_LINE_THRESHOLD = 5000


def _mono_font() -> QFont:
    font = QFont("Consolas", 9)
    style_hint_cls = getattr(QFont, "StyleHint", QFont)
    font.setStyleHint(getattr(style_hint_cls, "Monospace", getattr(style_hint_cls, "TypeWriter", 0)))
    return font


class _DropPlainTextEdit(QPlainTextEdit):
    """Plain-text editor that accepts dropped coordinate files (.csv/.txt/.xlsx...)."""

    fileDropped = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    event.acceptProposedAction()
                    return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    event.acceptProposedAction()
                    return
        super().dragMoveEvent(event)

    def dropEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    event.acceptProposedAction()
                    self.fileDropped.emit(url.toLocalFile())
                    return
        super().dropEvent(event)


class ConvertTask(QgsTask):
    """Background task for large multi-thousand-line conversions."""

    taskDone = pyqtSignal(int, object, object)
    taskFailed = pyqtSignal(int, str)

    def __init__(self, seq: int, text: str, opts: dict[str, Any]):
        super().__init__("DMS-DD Converter", TASK_CAN_CANCEL)
        self._seq = seq
        self._text = text
        self._opts = dict(opts)
        self._result: Optional[ConvertResult] = None
        self._table: Optional[TableResult] = None
        self._error = ""

    def run(self) -> bool:
        try:
            if self.isCanceled():
                return False
            self._result = convert(
                self._text,
                {
                    "decimal": self._opts["decimal"],
                    "idMode": self._opts["idMode"],
                    "order": self._opts["inOrder"],
                },
            )
            if self.isCanceled():
                return False
            self._table = build_table(self._result, self._opts)
            return True
        except Exception as exc:
            self._error = str(exc) or exc.__class__.__name__
            return False

    def finished(self, ok: bool) -> None:
        if ok and self._result is not None and self._table is not None:
            self.taskDone.emit(self._seq, self._result, self._table)
        elif not self.isCanceled():
            self.taskFailed.emit(self._seq, self._error or "Conversion failed")


class DmsDdConverterDockWidget(QgsDockWidget):
    """Native QGIS dock widget for pasting, converting, inspecting, and loading coordinates."""

    def __init__(self, iface, parent=None):
        super().__init__(APP_NAME, parent)
        self.setObjectName("DmsDdConverterDock")
        self.iface = iface

        self._opts: dict[str, Any] = dict(_DEFAULT_OPTS)
        self._result: Optional[ConvertResult] = None
        self._table: Optional[TableResult] = None
        self._src_name: str = ""
        self._is_example: bool = False
        self._last_layer_id: Optional[str] = None
        self._updating_controls: bool = False
        self._seq: int = 0
        self._active_task: Optional[ConvertTask] = None

        self._debounce_timer = QTimer(self)
        self._debounce_timer.setSingleShot(True)
        self._debounce_timer.setInterval(150)
        self._debounce_timer.timeout.connect(self._run_conversion)

        self._load_settings()
        self._build_ui()
        self._sync_controls_from_opts()
        self._restore_initial_input()

    # ---------- UI construction ----------
    def _build_ui(self) -> None:
        root = QWidget(self)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(6)

        # Top toolbar
        top_bar = QHBoxLayout()
        top_bar.setSpacing(4)
        self.open_btn = QPushButton("Open...", root)
        self.open_btn.setToolTip("Open a CSV, TXT, TSV, or Excel (.xlsx/.xlsm) file")
        self.open_btn.clicked.connect(self._open_file)
        top_bar.addWidget(self.open_btn)

        self.paste_btn = QPushButton("Paste", root)
        self.paste_btn.setToolTip("Replace input with clipboard text")
        self.paste_btn.clicked.connect(self._paste_clipboard)
        top_bar.addWidget(self.paste_btn)

        self.example_btn = QPushButton("Example", root)
        self.example_btn.setToolTip("Load mixed-format example coordinates")
        self.example_btn.clicked.connect(self._load_example)
        top_bar.addWidget(self.example_btn)

        self.clear_btn = QPushButton("Clear", root)
        self.clear_btn.clicked.connect(self._clear_input)
        top_bar.addWidget(self.clear_btn)

        self.swap_btn = QPushButton("Swap lat/lon", root)
        self.swap_btn.setCheckable(True)
        self.swap_btn.setToolTip("Read coordinate pairs without N/S/E/W in the opposite order")
        self.swap_btn.clicked.connect(self._toggle_swap)
        top_bar.addWidget(self.swap_btn)
        top_bar.addStretch(1)
        layout.addLayout(top_bar)

        self.src_label = QLabel("", root)
        self.src_label.setWordWrap(True)
        layout.addWidget(self.src_label)

        # Splitter between input box and results table
        splitter = QSplitter(ORIENT_VERTICAL, root)

        self.input_edit = _DropPlainTextEdit(splitter)
        self.input_edit.setFont(_mono_font())
        self.input_edit.setLineWrapMode(WRAP_NONE)
        self.input_edit.setPlaceholderText(
            "Paste coordinates from Excel, reports, or emails, or drop a CSV / TXT / XLSX file here...\n"
            "Great Pyramid of Giza, 29\xb0 58' 45.03\" N, 31\xb0 08' 03.69\" E\n"
            "Christ the Redeemer, -22.951933, -43.210461"
        )
        self.input_edit.textChanged.connect(self._on_input_changed)
        self.input_edit.fileDropped.connect(self._load_file_path)
        splitter.addWidget(self.input_edit)

        results_wrap = QWidget(splitter)
        results_layout = QVBoxLayout(results_wrap)
        results_layout.setContentsMargins(0, 0, 0, 0)
        results_layout.setSpacing(4)

        self.status_label = QLabel("", results_wrap)
        self.status_label.setWordWrap(True)
        results_layout.addWidget(self.status_label)

        self.detect_label = QLabel("", results_wrap)
        self.detect_label.setWordWrap(True)
        results_layout.addWidget(self.detect_label)

        # Output options bar
        fmt_row = QHBoxLayout()
        fmt_row.setSpacing(6)
        fmt_row.addWidget(QLabel("Output:", results_wrap))
        self.fmt_combo = QComboBox(results_wrap)
        for key, label in (
            ("auto", "Auto"),
            ("DD", "DD"),
            ("DMS", "DMS"),
            ("DDM", "DDM"),
            ("DD+DMS", "DD + DMS"),
        ):
            self.fmt_combo.addItem(label, key)
        self.fmt_combo.currentIndexChanged.connect(self._on_option_changed)
        fmt_row.addWidget(self.fmt_combo)

        self.style_combo = QComboBox(results_wrap)
        for key, label in _STYLE_ITEMS:
            self.style_combo.addItem(label, key)
        self.style_combo.setToolTip("DMS / DDM formatting style")
        self.style_combo.currentIndexChanged.connect(self._on_option_changed)
        fmt_row.addWidget(self.style_combo, 1)
        results_layout.addLayout(fmt_row)

        # Precision row
        dp_row = QHBoxLayout()
        dp_row.setSpacing(6)
        self.dd_dp_label = QLabel("DD:", results_wrap)
        self.dd_dp_combo = QComboBox(results_wrap)
        self.dd_dp_combo.currentIndexChanged.connect(self._on_option_changed)
        self.sec_dp_label = QLabel("Sec:", results_wrap)
        self.sec_dp_combo = QComboBox(results_wrap)
        self.sec_dp_combo.currentIndexChanged.connect(self._on_option_changed)
        self.min_dp_label = QLabel("Min:", results_wrap)
        self.min_dp_combo = QComboBox(results_wrap)
        self.min_dp_combo.currentIndexChanged.connect(self._on_option_changed)
        self.res_label = QLabel("", results_wrap)

        for w in (
            self.dd_dp_label,
            self.dd_dp_combo,
            self.sec_dp_label,
            self.sec_dp_combo,
            self.min_dp_label,
            self.min_dp_combo,
        ):
            dp_row.addWidget(w)
        dp_row.addWidget(self.res_label, 1)
        results_layout.addLayout(dp_row)

        # Collapsible reading & column options
        self.advanced_box = QgsCollapsibleGroupBox("Reading & Columns", results_wrap)
        self.advanced_box.setCollapsed(True)
        adv_form = QFormLayout(self.advanced_box)
        adv_form.setContentsMargins(6, 6, 6, 6)
        adv_form.setSpacing(4)

        self.dec_combo = QComboBox(self.advanced_box)
        self.dec_combo.addItem("Auto", "auto")
        self.dec_combo.addItem("Point (22.5)", "dot")
        self.dec_combo.addItem("Comma (22,5)", "comma")
        self.dec_combo.currentIndexChanged.connect(self._on_option_changed)
        adv_form.addRow("Decimal mark:", self.dec_combo)

        self.id_mode_combo = QComboBox(self.advanced_box)
        self.id_mode_combo.addItem("Auto", "auto")
        self.id_mode_combo.addItem("First word / column", "first")
        self.id_mode_combo.addItem("No ID column", "none")
        self.id_mode_combo.currentIndexChanged.connect(self._on_option_changed)
        adv_form.addRow("ID detection:", self.id_mode_combo)

        self.out_order_combo = QComboBox(self.advanced_box)
        self.out_order_combo.addItem("Lat, Lon", "latlon")
        self.out_order_combo.addItem("Lon, Lat (X, Y)", "lonlat")
        self.out_order_combo.currentIndexChanged.connect(self._on_option_changed)
        adv_form.addRow("Output order:", self.out_order_combo)

        self.out_delim_combo = QComboBox(self.advanced_box)
        self.out_delim_combo.addItem("Same as input", "match")
        self.out_delim_combo.addItem("Comma", ",")
        self.out_delim_combo.addItem("Tab (Excel)", "\t")
        self.out_delim_combo.addItem("Semicolon", ";")
        self.out_delim_combo.addItem("Space", " ")
        self.out_delim_combo.currentIndexChanged.connect(self._on_option_changed)
        adv_form.addRow("Copy separator:", self.out_delim_combo)

        self.out_header_combo = QComboBox(self.advanced_box)
        self.out_header_combo.addItem("Same as input", "match")
        self.out_header_combo.addItem("Include", "on")
        self.out_header_combo.addItem("Leave out", "off")
        self.out_header_combo.currentIndexChanged.connect(self._on_option_changed)
        adv_form.addRow("Header row:", self.out_header_combo)

        checks_row = QHBoxLayout()
        self.chk_id = QCheckBox("ID", self.advanced_box)
        self.chk_src = QCheckBox("Original values", self.advanced_box)
        self.chk_extra = QCheckBox("Other columns", self.advanced_box)
        for chk in (self.chk_id, self.chk_src, self.chk_extra):
            chk.stateChanged.connect(self._on_option_changed)
            checks_row.addWidget(chk)
        checks_row.addStretch(1)
        adv_form.addRow("Include:", checks_row)
        results_layout.addWidget(self.advanced_box)

        # Results table
        self.table = QTableWidget(results_wrap)
        self.table.setAlternatingRowColors(False)
        self.table.setSelectionBehavior(SELECT_ROWS)
        self.table.setSelectionMode(SINGLE_SELECTION)
        self.table.setEditTriggers(NO_EDIT_TRIGGERS)
        self.table.verticalHeader().setVisible(False)
        self.table.cellDoubleClicked.connect(self._copy_table_cell)
        results_layout.addWidget(self.table, 1)

        # Bottom actions
        bottom_bar = QHBoxLayout()
        bottom_bar.setSpacing(6)

        self.copy_btn = QToolButton(results_wrap)
        self.copy_btn.setText("Copy Table")
        self.copy_btn.setPopupMode(TOOLBTN_MENU_POPUP)
        copy_menu = QMenu(self.copy_btn)
        act_copy_table = QAction("Copy formatted table", copy_menu)
        act_copy_table.triggered.connect(self._copy_table_text)
        act_copy_pairs = QAction('Copy "lat, lon" pairs', copy_menu)
        act_copy_pairs.triggered.connect(self._copy_lat_lon_pairs)
        act_copy_wkt = QAction("Copy as WKT points", copy_menu)
        act_copy_wkt.triggered.connect(self._copy_wkt)
        act_copy_csv = QAction("Copy as CSV", copy_menu)
        act_copy_csv.triggered.connect(self._copy_csv)
        copy_menu.addAction(act_copy_table)
        copy_menu.addAction(act_copy_pairs)
        copy_menu.addAction(act_copy_wkt)
        copy_menu.addAction(act_copy_csv)
        self.copy_btn.setMenu(copy_menu)
        self.copy_btn.clicked.connect(self._copy_table_text)
        bottom_bar.addWidget(self.copy_btn)

        self.add_layer_btn = QPushButton("Add as Layer", results_wrap)
        self.add_layer_btn.setIcon(plugin_icon())
        self.add_layer_btn.setToolTip("Add converted coordinate pairs as an EPSG:4326 memory layer")
        self.add_layer_btn.clicked.connect(self._add_as_layer)
        bottom_bar.addWidget(self.add_layer_btn)

        self.zoom_btn = QPushButton("Zoom to Points", results_wrap)
        self.zoom_btn.setToolTip("Zoom the QGIS map canvas to the converted points")
        self.zoom_btn.clicked.connect(self._zoom_to_points)
        bottom_bar.addWidget(self.zoom_btn)
        bottom_bar.addStretch(1)
        results_layout.addLayout(bottom_bar)

        splitter.addWidget(results_wrap)
        splitter.setSizes([180, 340])
        layout.addWidget(splitter, 1)

        self.setWidget(root)

    # ---------- settings ----------
    def _load_settings(self) -> None:
        st = QgsSettings()
        raw = st.value(_SETTINGS_PREFIX + "options", "")
        if isinstance(raw, str) and raw:
            try:
                parsed = json.loads(raw)
                if isinstance(parsed, dict):
                    for k in _DEFAULT_OPTS:
                        if k in parsed:
                            self._opts[k] = parsed[k]
            except (TypeError, ValueError) as exc:
                log_message(f"Could not parse saved options: {exc}", MSG_WARNING)

    def _save_settings(self) -> None:
        st = QgsSettings()
        st.setValue(_SETTINGS_PREFIX + "options", json.dumps(self._opts))
        st.setValue(_SETTINGS_PREFIX + "seen", True)
        txt = self.input_edit.toPlainText()
        if not self._is_example and len(txt) <= 200000:
            st.setValue(_SETTINGS_PREFIX + "last_input", txt)
        elif self._is_example:
            st.setValue(_SETTINGS_PREFIX + "last_input", "")

    def _restore_initial_input(self) -> None:
        st = QgsSettings()
        seen = bool(st.value(_SETTINGS_PREFIX + "seen", False))
        last_input = st.value(_SETTINGS_PREFIX + "last_input", "")
        if isinstance(last_input, str) and last_input.strip():
            self.set_input_text(last_input, keep_order=True)
        elif not seen:
            self.set_input_text(EXAMPLE_TEXT, from_example=True)
        else:
            self._run_conversion()

    # ---------- control sync ----------
    @staticmethod
    def _set_combo_data(combo: QComboBox, value: Any) -> None:
        idx = combo.findData(value)
        if idx >= 0:
            combo.setCurrentIndex(idx)

    @staticmethod
    def _fill_dp_combo(combo: QComboBox, current_val: Any, auto_val: int, lo: int, hi: int) -> None:
        combo.clear()
        combo.addItem(f"Auto ({auto_val})", "auto")
        for i in range(lo, hi + 1):
            combo.addItem(str(i), str(i))
        target = "auto" if current_val == "auto" else str(current_val)
        idx = combo.findData(target)
        combo.setCurrentIndex(idx if idx >= 0 else 0)

    def _sync_controls_from_opts(self) -> None:
        self._updating_controls = True
        try:
            self._set_combo_data(self.fmt_combo, self._opts["format"])
            self._set_combo_data(self.style_combo, self._opts["style"])
            self._set_combo_data(self.dec_combo, self._opts["decimal"])
            self._set_combo_data(self.id_mode_combo, self._opts["idMode"])
            self._set_combo_data(self.out_order_combo, self._opts["order"])
            self._set_combo_data(self.out_delim_combo, self._opts["delim"])
            self._set_combo_data(self.out_header_combo, self._opts["header"])
            self.chk_id.setChecked(bool(self._opts["id"]))
            self.chk_src.setChecked(bool(self._opts["source"]))
            self.chk_extra.setChecked(bool(self._opts["extras"]))
            self._sync_swap_button()
        finally:
            self._updating_controls = False

    def _sync_swap_button(self) -> None:
        in_ord = self._opts.get("inOrder", "auto")
        on = in_ord in ("latlon", "lonlat")
        self.swap_btn.setChecked(on)
        if on:
            lbl = "longitude" if in_ord == "lonlat" else "latitude"
            self.swap_btn.setToolTip(f"Reading {lbl} first. Click to return to automatic")
        else:
            self.swap_btn.setToolTip("Read coordinate pairs without N/S/E/W in the opposite order")

    def _read_opts_from_controls(self) -> None:
        self._opts["format"] = self.fmt_combo.currentData() or "auto"
        self._opts["style"] = self.style_combo.currentData() or "sym"
        if self.dd_dp_combo.count() > 0:
            self._opts["ddDp"] = self.dd_dp_combo.currentData() or "auto"
        if self.sec_dp_combo.count() > 0:
            self._opts["secDp"] = self.sec_dp_combo.currentData() or "auto"
        if self.min_dp_combo.count() > 0:
            self._opts["minDp"] = self.min_dp_combo.currentData() or "auto"
        self._opts["decimal"] = self.dec_combo.currentData() or "auto"
        self._opts["idMode"] = self.id_mode_combo.currentData() or "auto"
        self._opts["order"] = self.out_order_combo.currentData() or "latlon"
        self._opts["delim"] = self.out_delim_combo.currentData() or "match"
        self._opts["header"] = self.out_header_combo.currentData() or "match"
        self._opts["id"] = self.chk_id.isChecked()
        self._opts["source"] = self.chk_src.isChecked()
        self._opts["extras"] = self.chk_extra.isChecked()

    # ---------- input / conversion ----------
    def set_input_text(
        self,
        text: str,
        src_name: str = "",
        from_example: bool = False,
        keep_order: bool = False,
    ) -> None:
        self._is_example = bool(from_example)
        self._src_name = src_name
        if not keep_order:
            self._opts["inOrder"] = "auto"
            self._sync_swap_button()
        self.input_edit.blockSignals(True)
        self.input_edit.setPlainText(text)
        self.input_edit.blockSignals(False)
        self._debounce_timer.stop()
        self._run_conversion()
        self._save_settings()

    def _on_input_changed(self) -> None:
        if self._is_example:
            self._is_example = False
        self._src_name = ""
        self._debounce_timer.start()

    def _on_option_changed(self) -> None:
        if self._updating_controls:
            return
        self._read_opts_from_controls()
        self._run_conversion()
        self._save_settings()

    def _cancel_active_task(self) -> None:
        if self._active_task is not None:
            self._active_task.cancel()
            self._active_task = None

    def _run_conversion(self) -> None:
        self._seq += 1
        seq = self._seq
        text = self.input_edit.toPlainText()
        self._cancel_active_task()

        if text.count("\n") >= _ASYNC_LINE_THRESHOLD:
            self.status_label.setText("Converting large input...")
            task = ConvertTask(seq, text, self._opts)
            task.taskDone.connect(self._on_task_done)
            task.taskFailed.connect(self._on_task_failed)
            self._active_task = task
            QgsApplication.taskManager().addTask(task)
            return

        res = convert(
            text,
            {
                "decimal": self._opts["decimal"],
                "idMode": self._opts["idMode"],
                "order": self._opts["inOrder"],
            },
        )
        tbl = build_table(res, self._opts)
        self._apply_results(res, tbl)

    def _on_task_done(self, seq: int, res: ConvertResult, tbl: TableResult) -> None:
        if seq != self._seq:
            return
        self._active_task = None
        self._apply_results(res, tbl)

    def _on_task_failed(self, seq: int, err: str) -> None:
        if seq != self._seq:
            return
        self._active_task = None
        self.status_label.setText(f"Conversion error: {err}")

    # ---------- rendering ----------
    def _apply_results(self, res: ConvertResult, tbl: TableResult) -> None:
        self._result = res
        self._table = tbl
        info = res.info

        if self._is_example:
            self.src_label.setText("Example data. Paste or open a file to replace it.")
        elif self._src_name:
            self.src_label.setText(f"Source: {self._src_name}")
        else:
            self.src_label.setText("")

        self._updating_controls = True
        try:
            auto_idx = self.fmt_combo.findData("auto")
            if auto_idx >= 0:
                self.fmt_combo.setItemText(auto_idx, f"Auto -> {info.suggest}")

            fmts = resolve_formats(res, self._opts)
            dp = resolve_dp(res, self._opts)

            self._fill_dp_combo(self.dd_dp_combo, self._opts["ddDp"], info.auto.dd, 0, 10)
            self._fill_dp_combo(self.sec_dp_combo, self._opts["secDp"], info.auto.sec, 0, 8)
            self._fill_dp_combo(self.min_dp_combo, self._opts["minDp"], info.auto.min, 0, 10)

            show_dd = "DD" in fmts
            show_dms = "DMS" in fmts
            show_ddm = "DDM" in fmts
            self.dd_dp_label.setVisible(show_dd)
            self.dd_dp_combo.setVisible(show_dd)
            self.sec_dp_label.setVisible(show_dms)
            self.sec_dp_combo.setVisible(show_dms)
            self.min_dp_label.setVisible(show_ddm)
            self.min_dp_combo.setVisible(show_ddm)
            self.style_combo.setEnabled(show_dms or show_ddm)

            res_parts = []
            if show_dd:
                res_parts.append(f"DD {ground_resolution('DD', dp['DD'])}")
            if show_dms:
                res_parts.append(f"Sec {ground_resolution('DMS', dp['DMS'])}")
            if show_ddm:
                res_parts.append(f"Min {ground_resolution('DDM', dp['DDM'])}")
            self.res_label.setText(" | ".join(res_parts))
        finally:
            self._updating_controls = False

        # Status & detection labels
        txt_empty = not self.input_edit.toPlainText().strip()
        if txt_empty:
            self.status_label.setText("Paste coordinates or open a file to begin.")
            self.detect_label.setText("")
        else:
            c = info.counts
            converted = c.ok + c.warn
            stat_parts = [f"{converted:,} converted"]
            if c.warn:
                stat_parts.append(f"{c.warn:,} to check")
            if c.err:
                stat_parts.append(f"{c.err:,} error(s)")
            if c.skip:
                stat_parts.append(f"{c.skip:,} skipped")
            self.status_label.setText(" \u00b7 ".join(stat_parts))

            det_parts = []
            kinds_text = " / ".join(k for k in ("DMS", "DDM", "DD") if info.kinds.get(k))
            if kinds_text:
                det_parts.append(f"Format: {kinds_text}")
            det_parts.append(f"Sep: {_DELIM_NAMES.get(info.delim or '', 'spaces')}")
            if info.dec_comma:
                det_parts.append("Decimal: comma")
            if info.shape == "single":
                det_parts.append("Single column")
            if info.order == "lonlat" and info.order_note:
                det_parts.append("Lon, Lat (>90\xb0)")
            if info.header_order and info.shape == "pair" and not info.column_mode and info.header_order != info.order:
                bare = any(
                    r.coords and len(r.coords) == 2 and not r.coords[0].axis and not r.coords[1].axis
                    for r in res.rows
                )
                if bare:
                    first = info.header_lon if info.header_order == "lonlat" else info.header_lat
                    det_parts.append(f"Check order: header has {first} first (try Swap lat/lon)")
            self.detect_label.setText(" \u00b7 ".join(det_parts))

        self._populate_table(tbl)

        has_pairs = bool(good_pairs(res))
        has_rows = any(ln.kind == "row" for ln in tbl.lines)
        self.copy_btn.setEnabled(has_rows)
        self.add_layer_btn.setEnabled(has_pairs)
        self.zoom_btn.setEnabled(has_pairs)

    def _populate_table(self, tbl: TableResult) -> None:
        row_lines = [ln for ln in tbl.lines if ln.kind == "row" and ln.r is not None]
        headers = ["#", "Status"] + [c.h for c in tbl.cols]

        self.table.setUpdatesEnabled(False)
        try:
            self.table.clear()
            self.table.setColumnCount(len(headers))
            self.table.setHorizontalHeaderLabels(headers)
            self.table.setRowCount(len(row_lines))

            warn_bg = QColor(245, 158, 11, 45)
            err_bg = QColor(239, 68, 68, 45)

            for r_idx, ln in enumerate(row_lines):
                r = ln.r
                if r is None:
                    continue
                if r.status == "err":
                    status_txt = "Error"
                    tip = "\n".join(r.errs)
                    bg = err_bg
                elif r.status == "warn":
                    status_txt = "Check"
                    tip = "\n".join(r.notes)
                    bg = warn_bg
                else:
                    status_txt = "OK"
                    tip = ""
                    bg = None

                num_item = QTableWidgetItem(str(r.line))
                num_item.setTextAlignment(ALIGN_RIGHT)
                st_item = QTableWidgetItem(status_txt)
                st_item.setTextAlignment(ALIGN_LEFT)
                if tip:
                    num_item.setToolTip(tip)
                    st_item.setToolTip(tip)
                if bg is not None:
                    num_item.setBackground(bg)
                    st_item.setBackground(bg)
                self.table.setItem(r_idx, 0, num_item)
                self.table.setItem(r_idx, 1, st_item)

                for c_idx, col in enumerate(tbl.cols, start=2):
                    val = col.f(r)
                    txt = "" if val is None else str(val)
                    if r.status == "err" and not txt and c_idx == 2 and r.errs:
                        txt = r.errs[0]
                    item = QTableWidgetItem(txt)
                    if tip:
                        item.setToolTip(tip)
                    if bg is not None:
                        item.setBackground(bg)
                    self.table.setItem(r_idx, c_idx, item)

            hdr = self.table.horizontalHeader()
            for idx in range(len(headers)):
                hdr.setSectionResizeMode(idx, HEADER_RESIZE_CONTENTS if idx < 2 else HEADER_INTERACTIVE)
            if len(headers) > 2:
                self.table.resizeColumnsToContents()
        finally:
            self.table.setUpdatesEnabled(True)

    # ---------- actions ----------
    def _push_message(self, text: str, level=MSG_INFO, duration: int = 4) -> None:
        if self.iface is not None and self.iface.messageBar() is not None:
            self.iface.messageBar().pushMessage(APP_NAME, text, level=level, duration=duration)

    def _delim_out(self) -> str:
        d = self._opts.get("delim", "match")
        if d != "match":
            return "\t" if d == "\\t" else d
        if self._result is not None and self._result.info.delim:
            return self._result.info.delim
        return ","

    def _open_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Open Coordinate File",
            "",
            "Coordinate files (*.csv *.txt *.tsv *.dat *.xyz *.prn *.asc *.xlsx *.xlsm);;All files (*.*)",
        )
        if path:
            self._load_file_path(path)

    def _load_file_path(self, path: str) -> None:
        try:
            text = read_any(path)
        except Exception as exc:
            self._push_message(f"Could not read {os.path.basename(path)}: {exc}", MSG_WARNING, 6)
            return
        self.set_input_text(text, src_name=os.path.basename(path))
        if self._result is not None:
            c = self._result.info.counts
            self._push_message(
                f"{os.path.basename(path)}: {c.ok + c.warn:,} converted"
                + (f", {c.err:,} with errors" if c.err else ""),
                MSG_SUCCESS,
            )

    def _paste_clipboard(self) -> None:
        cb = QApplication.clipboard()
        txt = cb.text() if cb is not None else ""
        if not txt:
            self._push_message("Clipboard does not contain text.", MSG_WARNING)
            return
        self.set_input_text(txt)

    def _load_example(self) -> None:
        self.set_input_text(EXAMPLE_TEXT, from_example=True)

    def _clear_input(self) -> None:
        self.set_input_text("")
        self.input_edit.setFocus()

    def _toggle_swap(self) -> None:
        if self._opts["inOrder"] != "auto":
            self._opts["inOrder"] = "auto"
            self._sync_swap_button()
            self._run_conversion()
            self._save_settings()
            self._push_message("Order: automatic again", MSG_INFO)
            return
        bare = (
            self._result is not None
            and not self._result.info.column_mode
            and self._result.info.shape == "pair"
            and any(
                r.coords and len(r.coords) == 2 and not r.coords[0].axis and not r.coords[1].axis
                for r in self._result.rows
            )
        )
        if not bare:
            self._sync_swap_button()
            self._push_message(
                "Nothing to swap: N/S/E/W letters or Lat / Lon column names already determine the order.",
                MSG_INFO,
            )
            return
        self._opts["inOrder"] = "latlon" if self._result.info.order == "lonlat" else "lonlat"
        self._sync_swap_button()
        self._run_conversion()
        self._save_settings()

    def _copy_to_clipboard(self, text: str, label: str) -> None:
        cb = QApplication.clipboard()
        if cb is not None and text:
            cb.setText(text)
            self._push_message(label, MSG_SUCCESS, 3)

    def _copy_table_cell(self, row: int, col: int) -> None:
        item = self.table.item(row, col)
        if item is not None and item.text():
            self._copy_to_clipboard(item.text(), f"Copied: {item.text()}")

    def _copy_table_text(self) -> None:
        if self._table is None:
            return
        txt = to_text(self._table, self._delim_out())
        if txt:
            self._copy_to_clipboard(txt, "Copied formatted table to clipboard.")

    def _copy_csv(self) -> None:
        if self._table is None:
            return
        self._copy_to_clipboard(to_csv(self._table), "Copied CSV to clipboard.")

    def _copy_lat_lon_pairs(self) -> None:
        if self._result is None:
            return
        pairs = good_pairs(self._result)
        if not pairs:
            return
        dp = resolve_dp(self._result, self._opts)
        lines = [
            f"{dd_str(r.lat.v, dp['DD'])}, {dd_str(r.lon.v, dp['DD'])}"
            for r in pairs
            if r.lat is not None and r.lon is not None
        ]
        self._copy_to_clipboard("\n".join(lines), 'Copied "lat, lon" pairs to clipboard.')

    def _copy_wkt(self) -> None:
        if self._result is None:
            return
        pairs = good_pairs(self._result)
        if not pairs:
            return
        dp = resolve_dp(self._result, self._opts)
        lines = [
            f"POINT ({dd_str(r.lon.v, dp['DD'])} {dd_str(r.lat.v, dp['DD'])})"
            for r in pairs
            if r.lat is not None and r.lon is not None
        ]
        self._copy_to_clipboard("\n".join(lines), "Copied WKT points (lon lat) to clipboard.")

    def _add_as_layer(self):
        if self._result is None:
            return None
        base = os.path.splitext(self._src_name)[0] if self._src_name else "Converted Coordinates"
        layer, count = build_memory_layer(self._result, self._opts, layer_name=base)
        if layer is None or count == 0:
            self._push_message("No valid coordinate pairs to add as a layer.", MSG_WARNING)
            return None
        QgsProject.instance().addMapLayer(layer)
        self._last_layer_id = layer.id()
        zoom_to_points(self.iface, self._result, layer=layer)
        self._push_message(f"Added layer '{layer.name()}' ({count:,} point(s), EPSG:4326).", MSG_SUCCESS)
        return layer

    def _zoom_to_points(self) -> None:
        layer = None
        if self._last_layer_id:
            layer = QgsProject.instance().mapLayer(self._last_layer_id)
        if not zoom_to_points(self.iface, self._result, layer=layer):
            self._push_message("No valid coordinate pairs to zoom to.", MSG_WARNING)

    def cleanup(self) -> None:
        self._debounce_timer.stop()
        self._cancel_active_task()
