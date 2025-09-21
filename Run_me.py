#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
csv_bucket_app.py
Queue-only PyQt GUI for batch processing, now with parallel CSV parsing.

Changes in this version:
 - "Add Folder…" allows multiple directory selection; each selected directory is added as a separate queue item.
 - Persistent JSON config saved at ~/.csv_bucket_config.json containing:
     * columns to sum, recursive flag, case-insensitive flag
     * output directory
     * queue (list of folder paths)
     * window geometry
     * row threshold / forgiveness (if you change the constants in the file they'll be saved too)
 - Config auto-saves on these events: add/remove/clear queue, edit columns (editingFinished), toggle checkboxes,
   browse/set output dir. Also saved on app exit. There are Save / Load buttons for manual control.
 - Keeps all previously added functionality (parallel parsing, row-count checks, workbook export).
 - NEW: checkbox to convert summed BTU to therms by multiplying by 1.00024e-5
"""
import os
import re
import sys
import uuid
import csv
import json
import tempfile
import traceback
from datetime import datetime
from collections import defaultdict, OrderedDict, Counter

from concurrent.futures import ProcessPoolExecutor, as_completed

# cap workers at 12 (or fewer if machine has fewer cores)
MAX_WORKERS = 12

# conversion factor: BTU -> therms
CONVERSION_FACTOR = 1.00024e-5

# Thresholds for row-count check (these are saved/loaded in config as well)
ROW_THRESHOLD = 8760          # target rows required (per column)
ROW_FORGIVENESS = 3          # allow this many rows missing
MIN_ROWS_REQUIRED = max(0, ROW_THRESHOLD - ROW_FORGIVENESS)

# path to config file (JSON)
CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".csv_bucket_config.json")

# Qt compatibility
QT_API = None
try:
    from PyQt6 import QtWidgets, QtCore, QtGui
    from PyQt6.QtCore import Qt
    QT_API = 6
except Exception:
    from PyQt5 import QtWidgets, QtCore, QtGui
    from PyQt5.QtCore import Qt
    QT_API = 5

# optional pandas/xlsxwriter/matplotlib
try:
    import pandas as pd
    HAVE_PANDAS = True
except Exception:
    HAVE_PANDAS = False

try:
    import xlsxwriter
    HAVE_XLSXWRITER = True
except Exception:
    HAVE_XLSXWRITER = False

import matplotlib
matplotlib.use("Agg")
from matplotlib.figure import Figure
try:
    from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
except Exception:
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas

# import core module
from csv_bucket_core import (
    BUCKETS, BUCKET_LABELS, BUCKET_INDEX, BUCKET_SHORT,
    numeric_clean, parse_cz_from_filename, parse_bucket_from_filename, parse_year_range_from_filename,
    find_csv_files, sum_columns_in_csv, compute_duplicate_mask, compute_decrease_mask,
    process_file_for_columns,  # worker-safe function
)

# add new error type for insufficient rows
ERROR_TYPES = ["UnmatchedPattern", "ColumnNotFound", "ZeroValue", "DuplicateInCZSummary", "DecreaseInCZRow", "InsufficientRows"]


# ----------------- Helpers ---------------------------------------------------
def sanitize_label(s):
    """Take a folder path or string and return a compact safe label for filenames/folders."""
    if not s:
        return "root"
    parts = s.split(";")
    first = parts[0]
    try:
        base = os.path.basename(first.strip()) or first.strip()
    except Exception:
        base = first.strip()
    lab = re.sub(r'[^A-Za-z0-9]+', '_', base)
    lab = re.sub(r'_+', '_', lab).strip('_')
    if not lab:
        lab = "batch"
    return lab


def format_queue_label(path):
    return f"{path}"


# ----------------- Matplotlib Canvas ---------------------------------------
class PlotCanvas(FigureCanvas):
    def __init__(self, parent=None):
        fig = Figure(figsize=(6, 4), tight_layout=True)
        self.ax = fig.add_subplot(111)
        super().__init__(fig)
        if parent is not None:
            self.setParent(parent)

    def draw_cz_summary(self, x_labels, series_dict, title="CZ Summary"):
        self.ax.clear()
        xs = list(range(len(x_labels)))
        for cz, vals in series_dict.items():
            y = vals
            self.ax.plot(xs, y, marker='o', label=str(cz))
        self.ax.set_title(title)
        self.ax.set_xlabel("Sq-ft bucket")
        self.ax.set_ylabel("Sum")
        self.ax.set_xticks(xs)
        self.ax.set_xticklabels(x_labels, rotation=0)
        self.ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.6)
        self.ax.legend(loc="best", ncol=2, fontsize="small")
        self.draw()


# ----------------- Main App -------------------------------------------------
class CSVBucketApp(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CSV Bucket Summarizer - Queue-only (Single Workbook per Batch, Parallel)")
        self.resize(1400, 920)
        central = QtWidgets.QWidget()
        self.setCentralWidget(central)
        root = QtWidgets.QVBoxLayout(central)

        # Top: Global options + Queue + Output
        top_layout = QtWidgets.QHBoxLayout()
        root.addLayout(top_layout)

        # Left column: Global options + queue controls
        left = QtWidgets.QVBoxLayout()
        top_layout.addLayout(left, 1)

        # Global options (apply to ALL queue items)
        opts_group = QtWidgets.QGroupBox("Global Options (applies to all queued batches)")
        opts_form = QtWidgets.QFormLayout(opts_group)
        self.columnsEdit = QtWidgets.QLineEdit()
        self.columnsEdit.setPlaceholderText("Columns to sum (comma-separated, e.g., 2, 22, 42, 67 or names)")
        opts_form.addRow("Columns to sum:", self.columnsEdit)

        self.chkRecursive = QtWidgets.QCheckBox("Scan subfolders (recursive)")
        self.chkRecursive.setChecked(True)
        opts_form.addRow(self.chkRecursive)

        self.chkCaseInsensitive = QtWidgets.QCheckBox("Case-insensitive header match")
        self.chkCaseInsensitive.setChecked(True)
        opts_form.addRow(self.chkCaseInsensitive)

        # NEW: conversion checkbox
        self.chkConvertBTU = QtWidgets.QCheckBox("Convert BTU → therms (× 1.00024e-5)")
        self.chkConvertBTU.setChecked(False)
        opts_form.addRow(self.chkConvertBTU)

        left.addWidget(opts_group)

        # Queue
        q_group = QtWidgets.QGroupBox("Batch Queue (one folder per run)")
        q_vbox = QtWidgets.QVBoxLayout(q_group)
        self.queueList = QtWidgets.QListWidget()
        q_vbox.addWidget(self.queueList, 1)
        q_btns1 = QtWidgets.QHBoxLayout()
        self.btnAddFolderToQueue = QtWidgets.QPushButton("Add Folder… (multi-select)")
        self.btnRemoveQueueSel = QtWidgets.QPushButton("Remove Selected")
        self.btnClearQueue = QtWidgets.QPushButton("Clear Queue")
        q_btns1.addWidget(self.btnAddFolderToQueue)
        q_btns1.addWidget(self.btnRemoveQueueSel)
        q_btns1.addWidget(self.btnClearQueue)
        q_vbox.addLayout(q_btns1)

        q_btns2 = QtWidgets.QHBoxLayout()
        self.btnProcessNext = QtWidgets.QPushButton("Process Next")
        self.btnProcessAll = QtWidgets.QPushButton("Process All")
        q_btns2.addWidget(self.btnProcessNext)
        q_btns2.addWidget(self.btnProcessAll)
        q_vbox.addLayout(q_btns2)

        left.addWidget(q_group)

        # Output directory chooser + Config buttons
        out_group = QtWidgets.QGroupBox("Output Location & Config")
        out_layout = QtWidgets.QVBoxLayout(out_group)
        out_h = QtWidgets.QHBoxLayout()
        self.outDirEdit = QtWidgets.QLineEdit()
        self.btnBrowseOutDir = QtWidgets.QPushButton("Browse…")
        out_h.addWidget(self.outDirEdit, 1)
        out_h.addWidget(self.btnBrowseOutDir)
        out_layout.addLayout(out_h)

        cfg_h = QtWidgets.QHBoxLayout()
        self.btnSaveConfig = QtWidgets.QPushButton("Save Config")
        self.btnLoadConfig = QtWidgets.QPushButton("Load Config")
        cfg_h.addWidget(self.btnSaveConfig)
        cfg_h.addWidget(self.btnLoadConfig)
        out_layout.addLayout(cfg_h)

        left.addWidget(out_group)

        # Right: Live view (Per-file / CZ Summary / Plot / Errors)
        right = QtWidgets.QVBoxLayout()
        top_layout.addLayout(right, 2)

        self.progress = QtWidgets.QProgressBar()
        self.progress.setMinimum(0)
        self.progress.setMaximum(100)
        self.progress.setValue(0)
        right.addWidget(self.progress)

        self.tabs = QtWidgets.QTabWidget()
        right.addWidget(self.tabs, 1)

        # Per-file tab (debug/inspection)
        perfile_tab = QtWidgets.QWidget()
        perfile_layout = QtWidgets.QVBoxLayout(perfile_tab)
        self.tablePerFile = QtWidgets.QTableWidget()
        headers_pf = ["Filename", "CZ", "Column"] + BUCKET_LABELS + ["RowCount"]
        self.tablePerFile.setColumnCount(len(headers_pf))
        self.tablePerFile.setHorizontalHeaderLabels(headers_pf)
        self.tablePerFile.setAlternatingRowColors(True)
        perfile_layout.addWidget(self.tablePerFile)
        self.tabs.addTab(perfile_tab, "Per-file (last run)")

        # CZ summary tab
        cz_tab = QtWidgets.QWidget()
        cz_layout = QtWidgets.QVBoxLayout(cz_tab)
        cz_ctrl = QtWidgets.QHBoxLayout()
        cz_layout.addLayout(cz_ctrl)
        cz_ctrl.addWidget(QtWidgets.QLabel("Column to summarize (last run view):"))
        self.cboSummaryColumn = QtWidgets.QComboBox()
        cz_ctrl.addWidget(self.cboSummaryColumn, 1)
        self.btnRefreshSummary = QtWidgets.QPushButton("Refresh Summary / Plot")
        cz_ctrl.addWidget(self.btnRefreshSummary)
        self.tableCZ = QtWidgets.QTableWidget()
        self.tableCZ.setAlternatingRowColors(True)
        cz_layout.addWidget(self.tableCZ, 2)
        self.tabs.addTab(cz_tab, "CZ Summary (last run)")

        # Plot tab
        plot_tab = QtWidgets.QWidget()
        plot_layout = QtWidgets.QVBoxLayout(plot_tab)
        self.canvas = PlotCanvas(plot_tab)
        plot_layout.addWidget(self.canvas, 1)
        self.tabs.addTab(plot_tab, "Plot (last run)")

        # Errors tab (last run)
        errors_tab = QtWidgets.QWidget()
        errors_layout = QtWidgets.QVBoxLayout(errors_tab)
        errors_layout.addWidget(QtWidgets.QLabel("Consolidated per-file error summary (one row per file) — last run"))
        self.tableErrorsSummary = QtWidgets.QTableWidget()
        errors_layout.addWidget(self.tableErrorsSummary, 1)
        errors_layout.addSpacing(10)
        errors_layout.addWidget(QtWidgets.QLabel("Full binary error matrix (0/1) — last run"))
        self.tableErrorsMatrix = QtWidgets.QTableWidget()
        errors_layout.addWidget(self.tableErrorsMatrix, 2)
        self.tabs.addTab(errors_tab, "Errors (last run)")

        # Log area
        right.addWidget(QtWidgets.QLabel("Log / Warnings:"))
        self.log = QtWidgets.QTextEdit()
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(160)
        right.addWidget(self.log, 1)

        # State (for the currently-processed scan)
        self.results_rows = []
        self.cz_summary = defaultdict(lambda: [0.0] * len(BUCKET_LABELS))
        self.cz_row_counts = defaultdict(lambda: [0] * len(BUCKET_LABELS))   # store counts aggregated per (cz,metric)
        self.columns_display_order = []
        self.cz_order = []
        self.file_stats = {}
        self.error_rows = []
        self.error_matrix = []

        # Connections
        self.btnAddFolderToQueue.clicked.connect(self.add_folder_to_queue)
        self.btnRemoveQueueSel.clicked.connect(self.remove_selected_queue)
        self.btnClearQueue.clicked.connect(self.clear_queue)
        self.btnProcessNext.clicked.connect(self._on_process_next_clicked)
        self.btnProcessAll.clicked.connect(self._on_process_all_clicked)
        self.btnBrowseOutDir.clicked.connect(self.browse_output_dir)

        self.btnRefreshSummary.clicked.connect(self.refresh_cz_summary_views)
        self.cboSummaryColumn.currentIndexChanged.connect(self.refresh_cz_summary_views)

        # config buttons
        self.btnSaveConfig.clicked.connect(self.save_config)
        self.btnLoadConfig.clicked.connect(self.load_config)

        # auto-save triggers
        self.columnsEdit.editingFinished.connect(self.save_config)
        self.chkRecursive.stateChanged.connect(lambda _s: self.save_config())
        self.chkCaseInsensitive.stateChanged.connect(lambda _s: self.save_config())
        self.chkConvertBTU.stateChanged.connect(lambda _s: self.save_config())  # auto-save the conversion setting
        # outDirEdit saved when Browse used; also add editingFinished in case user typed path
        self.outDirEdit.editingFinished.connect(self.save_config)

        # load config at startup
        QtCore.QTimer.singleShot(0, self.load_config)

    # ----------------- small ui helpers -------------------------------------
    def append_log(self, text):
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.log.append(f"[{ts}] {text}")

    def set_progress(self, frac):
        v = max(0, min(100, int(frac * 100)))
        self.progress.setValue(v)

    # ----------------- config load/save -------------------------------------
    def load_config(self):
        """Load persistent config from CONFIG_PATH (if present)."""
        try:
            if not os.path.exists(CONFIG_PATH):
                self.append_log(f"No config found at {CONFIG_PATH}. Using defaults.")
                return
            with open(CONFIG_PATH, "r", encoding="utf-8") as fh:
                cfg = json.load(fh)
        except Exception as e:
            self.append_log(f"Failed to load config: {e}")
            return

        try:
            # Basic fields
            cols = cfg.get("columns", "")
            self.columnsEdit.setText(cols)
            self.chkRecursive.setChecked(bool(cfg.get("recursive", True)))
            self.chkCaseInsensitive.setChecked(bool(cfg.get("case_insensitive", True)))
            self.chkConvertBTU.setChecked(bool(cfg.get("convert_btu", False)))
            outdir = cfg.get("output_dir", "")
            if outdir:
                self.outDirEdit.setText(outdir)

            # queue
            qlist = cfg.get("queue", [])
            self.queueList.clear()
            for p in qlist:
                if not p:
                    continue
                item = QtWidgets.QListWidgetItem(format_queue_label(p))
                item.setData(Qt.UserRole, {"path": p})
                self.queueList.addItem(item)

            # window geometry
            geom = cfg.get("window_geometry")
            if geom:
                try:
                    if isinstance(geom, dict):
                        x = int(geom.get("x", 100))
                        y = int(geom.get("y", 100))
                        w = int(geom.get("w", 1400))
                        h = int(geom.get("h", 920))
                        self.setGeometry(x, y, w, h)
                except Exception:
                    pass

            # thresholds (if stored)
            global ROW_THRESHOLD, ROW_FORGIVENESS, MIN_ROWS_REQUIRED
            if "row_threshold" in cfg:
                ROW_THRESHOLD = int(cfg.get("row_threshold", ROW_THRESHOLD))
            if "row_forgiveness" in cfg:
                ROW_FORGIVENESS = int(cfg.get("row_forgiveness", ROW_FORGIVENESS))
            MIN_ROWS_REQUIRED = max(0, ROW_THRESHOLD - ROW_FORGIVENESS)

            self.append_log(f"Config loaded from {CONFIG_PATH}")

        except Exception as e:
            self.append_log(f"Error applying config: {e}")

    def save_config(self):
        """Persist the current UI state to CONFIG_PATH (JSON)."""
        try:
            cfg = {
                "columns": self.columnsEdit.text().strip(),
                "recursive": bool(self.chkRecursive.isChecked()),
                "case_insensitive": bool(self.chkCaseInsensitive.isChecked()),
                "convert_btu": bool(self.chkConvertBTU.isChecked()),
                "output_dir": self.outDirEdit.text().strip(),
                "queue": [self.queueList.item(i).data(Qt.UserRole)["path"] for i in range(self.queueList.count())],
                "row_threshold": ROW_THRESHOLD,
                "row_forgiveness": ROW_FORGIVENESS,
                "window_geometry": {
                    "x": int(self.geometry().x()),
                    "y": int(self.geometry().y()),
                    "w": int(self.geometry().width()),
                    "h": int(self.geometry().height()),
                },
                "saved_at": datetime.now().isoformat(),
            }
            with open(CONFIG_PATH, "w", encoding="utf-8") as fh:
                json.dump(cfg, fh, indent=2)
            self.append_log(f"Config saved to {CONFIG_PATH}")
        except Exception as e:
            self.append_log(f"Failed to save config: {e}")

    # ----------------- queue / io -------------------------------------------
    def add_folder_to_queue(self):
        """
        Allow multiple directory selection and add each selected folder as a separate queue item.
        Uses a QFileDialog configured to allow selecting multiple directories (non-native dialog technique).
        """
        try:
            dlg = QtWidgets.QFileDialog(self, "Select one or more folders to add to queue")
            dlg.setFileMode(QtWidgets.QFileDialog.FileMode.Directory)
            dlg.setOption(QtWidgets.QFileDialog.Option.ShowDirsOnly, True)
            # To allow multiple directory selection, use DontUseNativeDialog (works cross-platform)
            dlg.setOption(QtWidgets.QFileDialog.Option.DontUseNativeDialog, True)
            dlg.setOption(QtWidgets.QFileDialog.Option.ReadOnly, False)
            # Important: allow multiple by switching to ExistingFiles file mode temporarily and back
            # Some Qt versions require setFileMode(QFileDialog.Directory) + DontUseNativeDialog to allow multi-select.
            if dlg.exec():
                selected = dlg.selectedFiles()
                added = 0
                for path in selected:
                    if path:
                        # normalize path
                        p = os.path.abspath(path)
                        # avoid duplicates
                        exists = False
                        for i in range(self.queueList.count()):
                            if self.queueList.item(i).data(Qt.UserRole)["path"] == p:
                                exists = True
                                break
                        if not exists:
                            item = QtWidgets.QListWidgetItem(format_queue_label(p))
                            item.setData(Qt.UserRole, {"path": p})
                            self.queueList.addItem(item)
                            added += 1
                if added:
                    self.append_log(f"Added {added} folder(s) to queue.")
                    self.save_config()
        except Exception as e:
            self.append_log(f"Add-folder failed: {e}")

    def remove_selected_queue(self):
        for it in self.queueList.selectedItems():
            row = self.queueList.row(it)
            self.queueList.takeItem(row)
        self.save_config()

    def clear_queue(self):
        self.queueList.clear()
        self.save_config()

    def browse_output_dir(self):
        path = QtWidgets.QFileDialog.getExistingDirectory(self, "Select Output Directory")
        if path:
            self.outDirEdit.setText(path)
            self.save_config()

    # ----------------- processing (queue) -----------------------------------
    def _on_process_all_clicked(self):
        """Process every item in the queue, one-by-one, auto-exporting a single workbook per batch."""
        if self.queueList.count() == 0:
            self.append_log("Queue empty: nothing to process.")
            return

        total = self.queueList.count()
        self.append_log(f"Processing all queue items ({total})...")
        try:
            self.btnProcessAll.setEnabled(False)
            self.btnProcessNext.setEnabled(False)
        except Exception:
            pass

        while self.queueList.count() > 0:
            try:
                self._on_process_next_clicked()
                QtWidgets.QApplication.processEvents()
            except Exception as e:
                self.append_log(f"Error while processing queue item: {e}")
                traceback.print_exc()
                try:
                    self.queueList.takeItem(0)
                except Exception:
                    pass

        try:
            self.btnProcessAll.setEnabled(True)
            self.btnProcessNext.setEnabled(True)
        except Exception:
            pass

        self.append_log("Finished processing all queue items.")

    def _on_process_next_clicked(self):
        """Process first queue item, create per-batch folder, write single unified workbook."""
        if self.queueList.count() == 0:
            self.append_log("Queue empty: nothing to process.")
            return
        item = self.queueList.item(0)
        meta = item.data(Qt.UserRole)
        batch_path = meta["path"]

        # columns are global and required
        cols_text = self.columnsEdit.text().strip()
        if not cols_text:
            self.append_log("No columns specified in global 'Columns to sum'. Skipping.")
            self.queueList.takeItem(0)
            self.save_config()
            return
        requested_cols = self._coerce_columns_input(cols_text)

        recursive = self.chkRecursive.isChecked()
        case_ins = self.chkCaseInsensitive.isChecked()

        self.append_log(f"Processing batch: {batch_path} with columns {requested_cols}")

        # Prepare output folder for this batch
        out_base = self.outDirEdit.text().strip() or os.getcwd()
        batch_label = sanitize_label(batch_path)
        batch_folder = os.path.join(out_base, batch_label)
        if os.path.exists(batch_folder):
            # make a unique timestamped subfolder to avoid clobbering
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            batch_folder = os.path.join(out_base, f"{batch_label}_{ts}")
        os.makedirs(batch_folder, exist_ok=True)

        # Workbook path
        ts_wb = datetime.now().strftime("%Y%m%d_%H%M%S")
        unified_xlsx_path = os.path.join(batch_folder, f"{batch_label}_{ts_wb}.xlsx")

        all_error_rows = []
        all_error_matrix = []

        wb = None
        if HAVE_XLSXWRITER:
            wb = xlsxwriter.Workbook(unified_xlsx_path)

        try:
            # Run once per requested column, accumulate errors
            for col_index, col in enumerate(requested_cols, start=1):
                try:
                    self.scan_and_compute(
                        roots_override=[batch_path],
                        requested_cols_override=[col],
                        treat_indices_override=False,      # removed from UI; always False here
                        case_ins_override=case_ins,
                        recursive_override=recursive,
                        metric_override=str(col)
                    )

                    if wb is not None:
                        # IMPORTANT: resolve the metric key before exporting
                        title_label, czs, cols_headers, data, dup_mask, dup_pairs, dec_mask, dec_pairs, counts_rows = \
                            self._build_summary_and_masks_for_metric(str(col))

                        if czs:
                            # sheet name should be the metric part of the title_label
                            sheet_name = self._sheet_name_from_title(title_label)
                            # write main CZ sheet (CZ tables + flags + chart)
                            self._export_cz_sheet_to_workbook(
                                wb, sheet_name, title_label, czs, cols_headers, data,
                                dup_mask, dup_pairs, dec_mask, dec_pairs,
                                counts_rows
                            )

                    # Accumulate errors across columns for Master_Errors sheet
                    all_error_rows.extend(self.error_rows)
                    all_error_matrix.extend(self.error_matrix)

                except Exception as e:
                    self.append_log(f"Error processing {batch_path} for column {col}: {e}")
                    traceback.print_exc()

            # After all columns, write master sheets once and close
            if wb is not None:
                self._export_master_errors_sheet_to_workbook(wb, "Master_Errors", all_error_rows, all_error_matrix)
                self._export_master_summary_sheet_to_workbook(wb, "Master_Summary", all_error_rows, all_error_matrix)
                wb.close()
                self.append_log(f"Unified workbook for batch written: {unified_xlsx_path}")

        finally:
            # remove item whether or not we succeeded
            try:
                self.queueList.takeItem(0)
                self.save_config()
            except Exception:
                pass

        self.append_log(f"Finished processing batch: {batch_path}")

    # ----------------- scanning & building (single column per call) ----------
    def scan_and_compute(self, roots_override=None, requested_cols_override=None,
                         treat_indices_override=None, case_ins_override=None,
                         recursive_override=None, metric_override=None):
        """
        Process a single run for exactly the provided requested column(s).
        Used by queue runner to compute each column independently.
        This now parallelizes per-file CSV reading/summing.
        """
        self.log.clear()
        self.set_progress(0)

        # reset per-run structures
        self.results_rows.clear()
        self.cz_summary.clear()
        self.cz_row_counts.clear()   # NEW
        self.columns_display_order.clear()
        self.cz_order.clear()
        self.file_stats = {}
        self.error_rows.clear()
        self.error_matrix.clear()

        self.tablePerFile.clearContents(); self.tablePerFile.setRowCount(0)
        self.tableCZ.clearContents(); self.tableCZ.setRowCount(0)
        self.tableErrorsSummary.clear(); self.tableErrorsMatrix.clear()
        self.canvas.draw_cz_summary([], OrderedDict())

        roots = [os.path.abspath(r) for r in roots_override or [] if r]
        if not roots:
            self.append_log("Internal: no roots provided to scan_and_compute.")
            return

        if requested_cols_override is None or not requested_cols_override:
            self.append_log("Internal: no requested column provided to scan_and_compute.")
            return
        requested_cols = requested_cols_override[:]

        treat_indices = bool(treat_indices_override)
        case_ins = bool(case_ins_override)
        recursive = bool(recursive_override)

        # get conversion setting
        apply_conversion = bool(self.chkConvertBTU.isChecked())

        csv_files = list(find_csv_files(roots, recursive=recursive))
        nfiles = len(csv_files)
        if nfiles == 0:
            self.append_log("No CSV files found.")
            return

        run_id = str(uuid.uuid4())
        run_ts = datetime.now().isoformat(timespec="seconds")
        run_root_label = ";".join(roots)

        self.append_log(f"Run id={run_id}  ts={run_ts}")
        self.append_log(f"Found {nfiles} CSV files. Processing in parallel (up to {min(MAX_WORKERS, os.cpu_count() or 1)} workers).")

        unmatched_files = []
        bucket_file_counts = Counter()
        total_rows_created = 0
        col_notes_all = defaultdict(list)
        cz_seen_ordered = OrderedDict()
        year_ranges_seen = OrderedDict()

        # ---- Parallel phase: submit one job per file
        workers = min(MAX_WORKERS, os.cpu_count() or 1)
        futures = []
        results = []

        try:
            with ProcessPoolExecutor(max_workers=workers) as ex:
                for path in csv_files:
                    futures.append(
                        ex.submit(
                            process_file_for_columns,
                            path,
                            requested_cols,
                            treat_indices,
                            case_ins,
                            HAVE_PANDAS
                        )
                    )

                completed = 0
                for fut in as_completed(futures):
                    try:
                        # worker returns (meta, col_sums, col_counts, col_notes)
                        meta, col_sums, col_counts, col_notes = fut.result()
                    except Exception as e:
                        # If a worker crashed, emulate an unmatched/errored file
                        meta = {
                            "filename": os.path.basename("unknown.csv"),
                            "filepath": "",
                            "cz": None,
                            "bucket_label": None,
                            "year": None,
                            "unmatched": True,
                            "error": str(e)
                        }
                        col_sums, col_counts, col_notes = {}, {}, {"*": f"Worker error: {e}"}

                    results.append((meta, col_sums, col_counts, col_notes))
                    completed += 1
                    self.set_progress(completed / max(1, nfiles))
                    if completed % 25 == 0 or completed == nfiles:
                        self.append_log(f"  Parsed {completed}/{nfiles} files...")

        except Exception as e:
            self.append_log(f"Parallel executor error: {e}")
            traceback.print_exc()

        # ---- Aggregation phase (main process)
        for meta, col_sums, col_counts, col_notes in results:
            path = meta.get("filepath", "")
            cz = meta.get("cz")
            bucket_label = meta.get("bucket_label")
            yr = meta.get("year")
            if yr:
                year_ranges_seen.setdefault(yr, True)
            if cz:
                cz_seen_ordered.setdefault(cz, True)

            # unmatched handling
            if bucket_label is None or cz is None or meta.get("unmatched"):
                unmatched_files.append(path or meta.get("filename", ""))
                notes = []
                if meta.get("error"):
                    notes.append(f"Error: {meta['error']}")
                notes.append("Unmatched pattern: CZ or bucket not found")
                entry = {
                    "filename": os.path.basename(path) if path else meta.get("filename", ""),
                    "filepath": path,
                    "cz": cz or "",
                    "column": "",
                    "buckets": [0.0] * len(BUCKET_LABELS),
                    "year": yr or "",
                    "notes": notes,
                    "flags": {"UnmatchedPattern": 1, "ColumnNotFound": 0, "ZeroValue": 0, "DuplicateInCZSummary": 0, "DecreaseInCZRow": 0, "InsufficientRows": 0},
                    "bucket_label": bucket_label or "",
                    "row_count": 0,
                }
                self.results_rows.append(entry)
                total_rows_created += 1
                continue

            # accumulate notes for requested columns
            notes_list = []
            if col_notes:
                for k, v in col_notes.items():
                    if v:
                        notes_list.append(v)
                        col_notes_all[k].append(v)

            bidx = BUCKET_INDEX.get(bucket_label, 0)

            # Create one result row per requested column (same as before)
            for req in requested_cols:
                display_key = None
                value = 0.0
                flag_obj = {"UnmatchedPattern": 0, "ColumnNotFound": 0, "ZeroValue": 0, "DuplicateInCZSummary": 0, "DecreaseInCZRow": 0, "InsufficientRows": 0}

                if isinstance(req, int):
                    # If only one column sum was produced, take that name/value
                    if len(col_sums) == 1:
                        display_key = next(iter(col_sums.keys()))
                        value = col_sums[display_key]
                        cnt = col_counts.get(display_key, 0)
                    else:
                        display_key = str(req)
                        if display_key in col_sums:
                            value = col_sums[display_key]
                            cnt = col_counts.get(display_key, 0)
                        else:
                            cnt = 0
                            flag_obj["ColumnNotFound"] = 1
                            value = 0.0
                else:
                    # name-based
                    matched = False
                    for k in col_sums.keys():
                        if k.lower().strip() == str(req).lower().strip():
                            display_key = k
                            value = col_sums[k]
                            cnt = col_counts.get(k, 0)
                            matched = True
                            break
                    if not matched:
                        if len(col_sums) == 1:
                            display_key = next(iter(col_sums.keys()))
                            value = col_sums[display_key]
                            cnt = col_counts.get(display_key, 0)
                        else:
                            display_key = str(req)
                            flag_obj["ColumnNotFound"] = 1
                            value = 0.0
                            cnt = 0

                # Apply conversion (BTU -> therms) if user requested it
                try:
                    if value is None:
                        value_num = 0.0
                    else:
                        value_num = float(value)
                except Exception:
                    value_num = 0.0

                if apply_conversion:
                    value_num *= CONVERSION_FACTOR

                if display_key not in self.columns_display_order:
                    self.columns_display_order.append(display_key)

                bvec = [0.0] * len(BUCKET_LABELS)
                bvec[bidx] = float(value_num) if value_num is not None else 0.0

                # set ZeroValue if small
                if abs(bvec[bidx]) < 1e-12:
                    flag_obj["ZeroValue"] = 1

                # set InsufficientRows if count below threshold
                try:
                    if isinstance(cnt, int) and cnt < MIN_ROWS_REQUIRED:
                        flag_obj["InsufficientRows"] = 1
                except Exception:
                    pass

                entry = {
                    "filename": os.path.basename(path),
                    "filepath": path,
                    "cz": cz,
                    "column": str(display_key),
                    "buckets": bvec,
                    "year": yr or "",
                    "notes": notes_list[:] if notes_list else [],
                    "flags": flag_obj,
                    "bucket_label": bucket_label,
                    "row_count": int(cnt) if isinstance(cnt, int) else 0,
                }
                self.results_rows.append(entry)
                total_rows_created += 1

                # aggregate sums (unchanged)
                key = (cz, str(display_key))
                vec = self.cz_summary[key]
                vec[bidx] += bvec[bidx]

                # aggregate counts (NEW)
                cnt_vec = self.cz_row_counts[key]
                try:
                    cnt_vec[bidx] += int(cnt) if isinstance(cnt, int) else 0
                except Exception:
                    pass

            bucket_file_counts[bucket_label] += 1

        self.cz_order = list(cz_seen_ordered.keys())
        years_list = list(year_ranges_seen.keys())
        if not years_list:
            year_label = "UNKNOWN"
        elif len(years_list) == 1:
            year_label = years_list[0]
        else:
            year_label = "MULTI"

        headers_pf = ["Filename", "CZ", "Column"] + BUCKET_LABELS + ["RowCount"]
        self.tablePerFile.setColumnCount(len(headers_pf))
        self.tablePerFile.setHorizontalHeaderLabels(headers_pf)
        self.tablePerFile.setRowCount(len(self.results_rows))
        for r, rr in enumerate(self.results_rows):
            fni = QtWidgets.QTableWidgetItem(rr["filename"])
            fni.setToolTip(rr["filepath"])
            self.tablePerFile.setItem(r, 0, fni)
            self.tablePerFile.setItem(r, 1, QtWidgets.QTableWidgetItem(rr["cz"]))
            self.tablePerFile.setItem(r, 2, QtWidgets.QTableWidgetItem(rr["column"]))
            for c, v in enumerate(rr["buckets"], start=3):
                it = QtWidgets.QTableWidgetItem(f"{v:,.6f}" if apply_conversion else f"{v:,.2f}")
                if QT_API == 6:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                else:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.tablePerFile.setItem(r, c, it)
            # Row count column
            rc_it = QtWidgets.QTableWidgetItem(str(rr.get("row_count", 0)))
            if QT_API == 6:
                rc_it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            else:
                rc_it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            if rr.get("flags", {}).get("InsufficientRows"):
                rc_it.setBackground(QtGui.QBrush(QtGui.QColor("#FFC0C0")))  # light red
            self.tablePerFile.setItem(r, 3 + len(BUCKET_LABELS), rc_it)

        self.tablePerFile.resizeColumnsToContents()
        self.tablePerFile.resizeRowsToContents()

        self.cboSummaryColumn.blockSignals(True)
        self.cboSummaryColumn.clear()
        for colname in self.columns_display_order:
            self.cboSummaryColumn.addItem(colname)
        self.cboSummaryColumn.blockSignals(False)

        self.refresh_cz_summary_views()

        self.file_stats = {
            "total_files_found": nfiles,
            "rows_created": total_rows_created,
            "bucket_file_counts": dict(bucket_file_counts),
            "unmatched_files": unmatched_files,
            "requested_columns": requested_cols,
            "treat_as_indices": treat_indices,
            "case_insensitive": case_ins,
            "czs_found": self.cz_order,
            "year_label": year_label,
            "years_list": years_list,
            "run_id": run_id,
            "run_ts": run_ts,
            "run_root_label": run_root_label,
            "converted_to_therms": apply_conversion,
        }

        self.append_log("\n--- Summary (this run) ---")
        self.append_log(f"CSV files processed: {nfiles}")
        self.append_log(f"Rows created (file × column): {total_rows_created}")
        self.append_log(f"CZs found: {', '.join(self.cz_order) if self.cz_order else '(none)'}")
        self.append_log(f"Years label: {year_label}")
        for b in BUCKET_LABELS:
            self.append_log(f"  {b}: {bucket_file_counts.get(b, 0)} files")
        if unmatched_files:
            self.append_log("\nFiles that did NOT match expected CZ/bucket pattern:")
            for p in unmatched_files[:200]:
                self.append_log(f"  - {p}")
            if len(unmatched_files) > 200:
                self.append_log(f"  ...and {len(unmatched_files) - 200} more")

        any_notes = False
        for k, notes in col_notes_all.items():
            if notes:
                any_notes = True
                self.append_log(f"\nNotes for requested column '{k}':")
                seen = set()
                for n in notes:
                    if n not in seen:
                        seen.add(n)
                        self.append_log(f"  - {n}")
        if not any_notes:
            self.append_log("\nNo column warnings.")

        self.build_error_dashboard()

    # --------------- key resolution helper ----------------------------------
    def _resolve_metric_key(self, metric_candidate):
        """
        Map a requested metric name/index to the actual resolved column key
        that was used to populate self.cz_summary during the last run.
        """
        if not self.columns_display_order:
            return metric_candidate

        # Exact string match first
        for k in self.columns_display_order:
            if str(k) == str(metric_candidate):
                return k

        # Case-insensitive / trimmed match
        cand = str(metric_candidate).strip().lower()
        for k in self.columns_display_order:
            if str(k).strip().lower() == cand:
                return k

        # If there's only one column in this run, that's the one
        if len(self.columns_display_order) == 1:
            return self.columns_display_order[0]

        return metric_candidate

    # --------------- CZ summary / plot --------------------------------------
    def _current_summary_column(self):
        if self.cboSummaryColumn.count() == 0:
            return None
        return self.cboSummaryColumn.currentText()

    def _bucket_mask_and_labels(self):
        idxs = list(range(len(BUCKET_LABELS)))
        x_labels = [BUCKET_SHORT.get(BUCKET_LABELS[i], BUCKET_LABELS[i]) for i in idxs]
        return idxs, x_labels

    def build_cz_summary_matrix(self, target_column):
        if not target_column:
            return [], [], []
        # Resolve the metric candidate to the actual key recorded in cz_summary
        target_column = self._resolve_metric_key(target_column)

        idxs, _xlabels = self._bucket_mask_and_labels()
        col_headers = [BUCKET_LABELS[i] for i in idxs]
        rows = []
        czs = self.cz_order if self.cz_order else sorted({k[0] for k in self.cz_summary.keys()})
        for cz in czs:
            key = (cz, target_column)
            vec = self.cz_summary.get(key, [0.0] * len(BUCKET_LABELS))
            rows.append([float(vec[i]) for i in idxs])
        return czs, col_headers, rows

    def refresh_cz_summary_views(self):
        target_col = self._current_summary_column()
        czs, cols, data = self.build_cz_summary_matrix(target_col)
        if czs and cols:
            headers = ["CZ", "Column"] + cols
            self.tableCZ.setColumnCount(len(headers))
            self.tableCZ.setHorizontalHeaderLabels(headers)
            self.tableCZ.setRowCount(len(czs))
            for r, cz in enumerate(czs):
                self.tableCZ.setItem(r, 0, QtWidgets.QTableWidgetItem(cz))
                self.tableCZ.setItem(r, 1, QtWidgets.QTableWidgetItem(target_col if target_col else ""))
                for c, v in enumerate(data[r], start=2):
                    it = QtWidgets.QTableWidgetItem(f"{v:,.6f}" if self.chkConvertBTU.isChecked() else f"{v:,.2f}")
                    if QT_API == 6:
                        it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                    else:
                        it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    self.tableCZ.setItem(r, c, it)
            self.tableCZ.resizeColumnsToContents()
            self.tableCZ.resizeRowsToContents()
        else:
            self.tableCZ.clear()
            self.tableCZ.setRowCount(0)
            self.tableCZ.setColumnCount(0)

        if czs and cols:
            _, x_labels = self._bucket_mask_and_labels()
            series = OrderedDict()
            for r, cz in enumerate(czs):
                series[cz] = [float(v) for v in data[r]]
            title = f"Summary – {target_col}"
            if self.chkConvertBTU.isChecked():
                title += " (therms)"
            self.canvas.draw_cz_summary(x_labels, series, title=title)
        else:
            self.canvas.draw_cz_summary([], OrderedDict(), title="Summary")

    # ----------------- Error dashboard (last run) ----------------------------
    def _compute_duplicate_mask(self, data, round_places=6, ignore_zero=True):
        return compute_duplicate_mask(data, round_places=round_places, ignore_zero=ignore_zero)

    def _compute_decrease_mask(self, data):
        return compute_decrease_mask(data)

    def build_error_dashboard(self):
        target_col = self._current_summary_column()
        czs, cols, data = self.build_cz_summary_matrix(target_col)
        dup_mask, dup_pairs, repeated_values_map = self._compute_duplicate_mask(data, round_places=6, ignore_zero=True)
        dec_mask, dec_pairs = self._compute_decrease_mask(data)

        files_by_cz_bucket = defaultdict(list)
        for idx, rr in enumerate(self.results_rows):
            cz = rr.get("cz", "")
            bidx = None
            for i, bv in enumerate(rr["buckets"]):
                if abs(float(bv)) > 1e-12:
                    bidx = i
                    break
            files_by_cz_bucket[(cz, bidx)].append(idx)

        self.error_rows = []
        self.error_matrix = []

        idxs, _xlabels = self._bucket_mask_and_labels()
        cz_to_row = {cz: r for r, cz in enumerate(czs)} if czs else {}

        for i, rr in enumerate(self.results_rows):
            flags = dict(rr.get("flags", {k: 0 for k in ERROR_TYPES}))
            cz = rr.get("cz", "")
            file_bidx = None
            file_val = 0.0
            for bi, bv in enumerate(rr["buckets"]):
                if abs(float(bv)) > 1e-12:
                    file_bidx = bi
                    file_val = float(bv)
                    break

            if file_bidx is not None and cz in cz_to_row:
                row_idx = cz_to_row[cz]
                if file_bidx in idxs:
                    col_pos = idxs.index(file_bidx)
                    if dup_mask and dup_mask[row_idx][col_pos]:
                        flags["DuplicateInCZSummary"] = 1
                    if dec_mask and dec_mask[row_idx][col_pos]:
                        flags["DecreaseInCZRow"] = 1

            if rr.get("notes"):
                for n in rr["notes"]:
                    if "not found" in n.lower() or "ignored" in n.lower():
                        flags["ColumnNotFound"] = 1

            if file_bidx is not None and abs(file_val) < 1e-12:
                flags["ZeroValue"] = 1

            # InsufficientRows already set during scan when building entries

            flag_names = [k for k, v in flags.items() if v]
            flags_summary = ";".join(flag_names) if flag_names else ""

            erec = {
                "filename": rr.get("filename", ""),
                "filepath": rr.get("filepath", ""),
                "cz": cz,
                "column": rr.get("column", ""),
                "bucket_label": rr.get("bucket_label", ""),
                "year": rr.get("year", ""),
                "value": file_val,
                "flags_summary": flags_summary,
            }
            self.error_rows.append(erec)
            vec = [int(flags.get(k, 0)) for k in ERROR_TYPES]
            self.error_matrix.append(vec)

        self.populate_error_tables_ui()

    def populate_error_tables_ui(self):
        headers_top = ["Filename", "CZ", "Column", "Bucket", "Year", "Value", "Flags"]
        self.tableErrorsSummary.setColumnCount(len(headers_top))
        self.tableErrorsSummary.setHorizontalHeaderLabels(headers_top)
        self.tableErrorsSummary.setRowCount(len(self.error_rows))
        yellow_brush = QtGui.QBrush(QtGui.QColor("#FFF2CC"))  # light yellow

        for r, er in enumerate(self.error_rows):
            has_flag = bool(er.get("flags_summary"))
            item_fname = QtWidgets.QTableWidgetItem(er["filename"])
            item_cz = QtWidgets.QTableWidgetItem(er["cz"])
            item_col = QtWidgets.QTableWidgetItem(er["column"])
            item_bucket = QtWidgets.QTableWidgetItem(er["bucket_label"])
            item_year = QtWidgets.QTableWidgetItem(er["year"])
            it_val = QtWidgets.QTableWidgetItem(f"{er['value']:,.6f}" if self.chkConvertBTU.isChecked() else f"{er['value']:,.2f}")
            if QT_API == 6:
                it_val.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            else:
                it_val.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            it_flags = QtWidgets.QTableWidgetItem(er["flags_summary"])
            if er["flags_summary"]:
                it_flags.setForeground(QtGui.QBrush(QtGui.QColor("red")))

            items = [item_fname, item_cz, item_col, item_bucket, item_year, it_val, it_flags]
            for c, it in enumerate(items):
                if has_flag:
                    it.setBackground(yellow_brush)
                self.tableErrorsSummary.setItem(r, c, it)

        self.tableErrorsSummary.resizeColumnsToContents()
        self.tableErrorsSummary.resizeRowsToContents()

        headers_mat = ["Filename"] + ERROR_TYPES
        self.tableErrorsMatrix.setColumnCount(len(headers_mat))
        self.tableErrorsMatrix.setHorizontalHeaderLabels(headers_mat)
        self.tableErrorsMatrix.setRowCount(len(self.error_matrix))
        for r, vec in enumerate(self.error_matrix):
            fname_item = QtWidgets.QTableWidgetItem(self.error_rows[r]["filename"])
            row_has_flag = any(int(v) for v in vec)
            if row_has_flag:
                fname_item.setBackground(yellow_brush)
            self.tableErrorsMatrix.setItem(r, 0, fname_item)
            for c, v in enumerate(vec, start=1):
                it = QtWidgets.QTableWidgetItem(str(v))
                if v:
                    it.setForeground(QtGui.QBrush(QtGui.QColor("red")))
                if QT_API == 6:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                else:
                    it.setTextAlignment(Qt.AlignCenter)
                if row_has_flag:
                    it.setBackground(yellow_brush)
                self.tableErrorsMatrix.setItem(r, c, it)
        self.tableErrorsMatrix.resizeColumnsToContents()
        self.tableErrorsMatrix.resizeRowsToContents()

    # ----------------- workbook writers -------------------------------------
    def _export_cz_sheet_to_workbook(self, wb, sheet_name, title_label, czs, cols, data, dup_mask, dup_pairs, dec_mask, dec_pairs, counts_rows):
        ws = wb.add_worksheet(sheet_name[:31])
        fmt_title = wb.add_format({"bold": True, "font_size": 14})
        fmt_header = wb.add_format({"bold": True, "bg_color": "#D9D9D9", "border": 1})
        fmt_header_center = wb.add_format({"bold": True, "bg_color": "#D9D9D9", "border": 1, "align": "center"})
        fmt_num = wb.add_format({"num_format": "#,##0.00", "border": 1})
        fmt_yellow = wb.add_format({"num_format": "#,##0.00", "bg_color": "#FFEB84", "border": 1})
        fmt_orange = wb.add_format({"num_format": "#,##0.00", "bg_color": "#FFC000", "border": 1})
        fmt_red = wb.add_format({"font_color": "red", "border": 1, "align": "center"})
        fmt_text = wb.add_format({"border": 1})
        fmt_bold = wb.add_format({"bold": True})
        fmt_right = wb.add_format({"align": "right"})

        # NEW formats for counts
        fmt_count = wb.add_format({"border": 1, "num_format": "0"})
        fmt_count_warn = wb.add_format({"border": 1, "num_format": "0", "font_color": "red", "bg_color": "#FFD7D7"})
        fmt_count_bold = wb.add_format({"border": 1, "bold": True, "num_format": "0"})

        row = 0
        ws.write(row, 0, title_label, fmt_title)
        row += 2

        # main table
        ws.write(row, 0, "CZ", fmt_header)
        ws.write(row, 1, "Column", fmt_header)
        for c, h in enumerate(cols, start=2):
            ws.write(row, c, h, fmt_header_center)
        data_start_row = row + 1
        data_start_col = 2
        row = data_start_row
        # Extract metric name from label
        metric = ""
        if "–" in title_label:
            try:
                metric = title_label.split("–")[1].strip()
                # title is "CZ Summary – <metric> – Years: ..."; isolate <metric>
                metric = metric.split("–")[0].strip()
            except Exception:
                metric = self._current_summary_column() or "metric"
        else:
            # fallback for hyphen-minus variants
            try:
                metric = re.sub(r'(?i)^CZ\s*Summary\s*[-]\s*', '', title_label).split("Years:")[0].strip()
            except Exception:
                metric = self._current_summary_column() or "metric"

        for i, cz in enumerate(czs):
            ws.write(row, 0, cz, fmt_text)
            ws.write(row, 1, metric, fmt_text)
            for j, v in enumerate(data[i], start=2):
                is_dup = bool(dup_mask[i][j-2])
                is_dec = bool(dec_mask[i][j-2])
                fmt = fmt_num
                if is_dec:
                    fmt = fmt_orange
                elif is_dup:
                    fmt = fmt_yellow
                ws.write_number(row, j, float(v), fmt)
            row += 1

        ws.set_column(0, 1, 14)
        ws.set_column(2, 2 + len(cols) - 1, 12)

        # Duplicate table
        row += 2
        ws.write(row, 0, "Repeated #s", fmt_bold)
        ws.write(row, 2 + len(cols) - 1, "# of pairs detected", fmt_right)
        ws.write(row, 2 + len(cols), dup_pairs, fmt_bold)
        row += 1
        ws.write(row, 0, "CZ", fmt_header)
        ws.write(row, 1, "Column", fmt_header)
        for c, h in enumerate(cols, start=2):
            ws.write(row, c, h, fmt_header_center)
        row += 1
        for i, cz in enumerate(czs):
            ws.write(row, 0, cz, fmt_text)
            ws.write(row, 1, metric, fmt_text)
            for j in range(len(cols)):
                val = dup_mask[i][j]
                fmt = (wb.add_format({"font_color": "red", "border": 1, "align": "center"})
                       if val else wb.add_format({"border": 1}))
                ws.write_number(row, 2 + j, val, fmt)
            row += 1

        # Decrease table
        row += 2
        ws.write(row, 0, "en2 < en1", fmt_bold)
        ws.write(row, 2 + len(cols) - 1, "# of pairs detected", fmt_right)
        ws.write(row, 2 + len(cols), dec_pairs, fmt_bold)
        row += 1
        ws.write(row, 0, "CZ", fmt_header)
        ws.write(row, 1, "Column", fmt_header)
        for c, h in enumerate(cols, start=2):
            ws.write(row, c, h, fmt_header_center)
        row += 1
        for i, cz in enumerate(czs):
            ws.write(row, 0, cz, fmt_text)
            ws.write(row, 1, metric, fmt_text)
            for j in range(len(cols)):
                val = dec_mask[i][j]
                fmt = (wb.add_format({"font_color": "red", "border": 1, "align": "center"})
                       if val else wb.add_format({"border": 1}))
                ws.write_number(row, 2 + j, val, fmt)
            row += 1

        # Row counts table (NEW) - aggregated non-empty numeric rows per CZ & bucket
        row += 2
        ws.write(row, 0, f"Row counts (non-empty numeric rows) - threshold: {ROW_THRESHOLD} (forgiveness {ROW_FORGIVENESS})", fmt_bold)
        ws.write(row, 2 + len(cols) - 1, "# of cells below threshold", fmt_right)
        # compute below-threshold count
        below_count = 0
        for cz in czs:
            counts_vec = counts_rows.get(cz, [0]*len(cols)) if isinstance(counts_rows, dict) else [0]*len(cols)
            for j, cnt in enumerate(counts_vec):
                if cnt < MIN_ROWS_REQUIRED:
                    below_count += 1
        ws.write(row, 2 + len(cols), below_count, fmt_bold)
        row += 1

        ws.write(row, 0, "CZ", fmt_header)
        ws.write(row, 1, "Column", fmt_header)
        for c, h in enumerate(cols, start=2):
            ws.write(row, c, h, fmt_header_center)
        row += 1

        for i, cz in enumerate(czs):
            ws.write(row, 0, cz, fmt_text)
            ws.write(row, 1, metric, fmt_text)
            # retrieve aggregated counts per CZ (counts_rows expected to be dict cz->list)
            counts_vec = counts_rows.get(cz, [0]*len(cols)) if isinstance(counts_rows, dict) else [0]*len(cols)
            for j, cnt in enumerate(counts_vec):
                if cnt < MIN_ROWS_REQUIRED:
                    ws.write_number(row, 2 + j, int(cnt), fmt_count_warn)
                else:
                    ws.write_number(row, 2 + j, int(cnt), fmt_count)
            row += 1

        # Chart
        chart = wb.add_chart({"type": "line"})
        chart.set_size({"width": 1008, "height": 720})
        for r in range(data_start_row, data_start_row + len(czs)):
            chart.add_series({
                "name":       [sheet_name[:31], r, 0],
                "categories": [sheet_name[:31], data_start_row - 1, data_start_col, data_start_row - 1, data_start_col + len(cols) - 1],
                "values":     [sheet_name[:31], r, data_start_col, r, data_start_col + len(cols) - 1],
                "marker":     {"type": "automatic"},
            })
        chart.set_title({"name": f"CZ Summary – {metric}"})
        chart.set_x_axis({"name": "Sq-ft bucket"})
        chart.set_y_axis({"name": "Sum"})
        chart.set_legend({"position": "right"})
        ws.insert_chart(data_start_row, data_start_col + len(cols) + 2, chart, {"x_offset": 25, "y_offset": 10})
        ws.freeze_panes(data_start_row, data_start_col)

    def _export_master_errors_sheet_to_workbook(self, wb, sheet_name, rows, matrix):
        ws = wb.add_worksheet(sheet_name[:31])
        fmt_title = wb.add_format({"bold": True, "font_size": 14})
        fmt_header = wb.add_format({"bold": True, "bg_color": "#D9D9D9", "border": 1})
        fmt_text = wb.add_format({"border": 1})
        fmt_num = wb.add_format({"num_format": "#,##0.00", "border": 1})
        fmt_red = wb.add_format({"font_color": "red", "border": 1, "align": "center"})
        fmt_center = wb.add_format({"align": "center", "border": 1})
        fmt_highlight_text = wb.add_format({"border": 1, "bg_color": "#FFF2CC"})
        fmt_highlight_num = wb.add_format({"num_format": "#,##0.00", "border": 1, "bg_color": "#FFF2CC"})
        fmt_highlight_red = wb.add_format({"font_color": "red", "border": 1, "align": "center", "bg_color": "#FFF2CC"})
        fmt_highlight_center = wb.add_format({"align": "center", "border": 1, "bg_color": "#FFF2CC"})

        year_label = self.file_stats.get("year_label", "UNKNOWN")

        row = 0
        ws.write(row, 0, f"Errors Master - Years: {year_label}", fmt_title)
        row += 2

        top_hdr = ["Filename", "CZ", "Column", "Bucket", "Year", "Value", "Flags"]
        for c, h in enumerate(top_hdr):
            ws.write(row, c, h, fmt_header)
        row += 1

        for er in rows:
            has_flags = bool(er.get("flags_summary"))
            if has_flags:
                ws.write(row, 0, er.get("filename", ""), fmt_highlight_text)
                ws.write(row, 1, er.get("cz", ""), fmt_highlight_text)
                ws.write(row, 2, er.get("column", ""), fmt_highlight_text)
                ws.write(row, 3, er.get("bucket_label", ""), fmt_highlight_text)
                ws.write(row, 4, er.get("year", ""), fmt_highlight_text)
                try:
                    ws.write_number(row, 5, float(er.get("value", 0.0)), fmt_highlight_num)
                except Exception:
                    ws.write(row, 5, str(er.get("value", "")), fmt_highlight_text)
                flags = er.get("flags_summary", "")
                ws.write(row, 6, flags, fmt_highlight_red if flags else fmt_highlight_text)
            else:
                ws.write(row, 0, er.get("filename", ""), fmt_text)
                ws.write(row, 1, er.get("cz", ""), fmt_text)
                ws.write(row, 2, er.get("column", ""), fmt_text)
                ws.write(row, 3, er.get("bucket_label", ""), fmt_text)
                ws.write(row, 4, er.get("year", ""), fmt_text)
                try:
                    ws.write_number(row, 5, float(er.get("value", 0.0)), fmt_num)
                except Exception:
                    ws.write(row, 5, str(er.get("value", "")), fmt_text)
                ws.write(row, 6, er.get("flags_summary", ""), fmt_text)
            row += 1

        row += 2
        ws.write(row, 0, "Full Error Matrix (0/1)", fmt_title)
        row += 1
        headers_mat = ["Filename"] + ERROR_TYPES
        for c, h in enumerate(headers_mat):
            ws.write(row, c, h, fmt_header)
        row += 1
        for i, vec in enumerate(matrix):
            row_has_flag = any(int(v) for v in vec)
            filename = rows[i].get("filename", "") if i < len(rows) else ""
            if row_has_flag:
                ws.write(row, 0, filename, fmt_highlight_text)
                for j, v in enumerate(vec):
                    fmt = fmt_highlight_red if v else fmt_highlight_center
                    ws.write_number(row, 1 + j, int(v), fmt)
            else:
                ws.write(row, 0, filename, fmt_text)
                for j, v in enumerate(vec):
                    fmt = fmt_red if v else fmt_center
                    ws.write_number(row, 1 + j, int(v), fmt)
            row += 1

        ws.set_column(0, 0, 28)
        ws.set_column(1, 6, 14)

    def _export_master_summary_sheet_to_workbook(self, wb, sheet_name, merged_rows, merged_matrix):
        ws = wb.add_worksheet(sheet_name[:31])
        fmt_header = wb.add_format({"bold": True, "bg_color": "#D9D9D9", "border": 1})
        fmt_text = wb.add_format({"border": 1})
        fmt_center = wb.add_format({"align": "center", "border": 1})
        fmt_red_center = wb.add_format({"align": "center", "border": 1, "font_color": "red"})

        by_metric = {}
        for i, er in enumerate(merged_rows):
            metric = er.get("column", "")
            if metric not in by_metric:
                by_metric[metric] = {"__total__": 0, **{k: 0 for k in ERROR_TYPES}}
            by_metric[metric]["__total__"] += 1
            for j, et in enumerate(ERROR_TYPES):
                try:
                    v = int(merged_matrix[i][j])
                except Exception:
                    v = 0
                by_metric[metric][et] += v

        row = 0
        ws.write(row, 0, "Metric", fmt_header)
        ws.write(row, 1, "Runs", fmt_header)
        for j, et in enumerate(ERROR_TYPES, start=2):
            ws.write(row, j, et, fmt_header)
        row += 1

        total_runs = 0
        agg = {et: 0 for et in ERROR_TYPES}
        for metric in sorted(by_metric.keys()):
            rec = by_metric[metric]
            ws.write(row, 0, metric, fmt_text)
            ws.write(row, 1, rec.get("__total__", 0), fmt_center)
            total_runs += rec.get("__total__", 0)
            for j, et in enumerate(ERROR_TYPES, start=2):
                val = rec.get(et, 0)
                ws.write(row, j, val, fmt_red_center if val > 0 else fmt_center)
                agg[et] += val
            row += 1

        row += 1
        ws.write(row, 0, "Grand Total Runs", fmt_header)
        ws.write(row, 1, total_runs, fmt_center)
        for j, et in enumerate(ERROR_TYPES, start=2):
            ws.write(row, j, agg[et], fmt_center)

        ws.set_column(0, 0, 24)
        ws.set_column(1, 1, 10)
        ws.set_column(2, 2 + len(ERROR_TYPES) - 1, 16)

    # ----------------- summary helpers for export ----------------------------
    def _build_summary_and_masks_for_metric(self, metric_name):
        if not metric_name:
            return None, [], [], [], [], 0, [], 0, {}
        # Resolve candidate -> actual key used in self.cz_summary for this run
        metric_name = self._resolve_metric_key(metric_name)

        idxs, _ = self._bucket_mask_and_labels()
        col_headers = [BUCKET_LABELS[i] for i in idxs]
        rows = []
        czs = self.cz_order if self.cz_order else sorted({k[0] for k in self.cz_summary.keys()})
        for cz in czs:
            key = (cz, metric_name)
            vec = self.cz_summary.get(key, [0.0] * len(BUCKET_LABELS))
            rows.append([float(vec[i]) for i in idxs])

        if not czs:
            return None, [], [], [], [], 0, [], 0, {}

        dup_mask, dup_pairs, _ = self._compute_duplicate_mask(rows, round_places=6, ignore_zero=True)
        dec_mask, dec_pairs = self._compute_decrease_mask(rows)
        year_label = self.file_stats.get("year_label", "UNKNOWN")

        title_label = f"CZ Summary – {metric_name} – Years: {year_label}"
        # Append units note if conversion applied
        if self.file_stats.get("converted_to_therms"):
            title_label += " (therms)"

        # Build counts_rows dict: cz -> list of ints (counts for each bucket)
        counts_rows = {}
        for i, cz in enumerate(czs):
            key = (cz, metric_name)
            counts_rows[cz] = list(self.cz_row_counts.get(key, [0]*len(BUCKET_LABELS)))

        return title_label, czs, col_headers, rows, dup_mask, dup_pairs, dec_mask, dec_pairs, counts_rows

    # ----------------- utilities --------------------------------------------
    def _coerce_columns_input(self, text):
        out = []
        for piece in re.split(r'[,\n]+', text.strip()):
            p = piece.strip()
            if not p:
                continue
            if re.fullmatch(r'\d+', p):
                out.append(int(p))
            else:
                out.append(p)
        return out

    def _sheet_name_from_title(self, title_label):
        """
        Extract the sheet name from title_label which is expected like:
          "CZ Summary – <metric> – Years: 1978-1983"
        We want "<metric>" to be the sheet name (sanitized and <=31 chars).
        Handles en-dash and hyphen-minus separators robustly.
        """
        if not title_label:
            return "Summary"
        s = str(title_label)
        # Remove leading "CZ Summary" (case-insensitive), tolerating spaces and dash variants
        s = re.sub(r'(?i)^\s*CZ\s*Summary\s*[–-]\s*', '', s).strip()
        # Split off the "Years:" portion if present
        if "Years:" in s:
            left = s.split("Years:")[0].strip()
        else:
            # Try splitting by '– Years' or '- Years' (safeguard)
            left = re.split(r'\s*[–-]\s*Years', s)[0].strip()

        # Remove characters not allowed in Excel sheet names: : \ / ? * [ ]
        left = re.sub(r'[:\\/*?\[\]]+', '', left).strip()
        if not left:
            left = "Summary"
        # Truncate to 31 chars (Excel limit)
        if len(left) > 31:
            left = left[:31]
        return left

    # ensure config saved on exit
    def closeEvent(self, ev):
        try:
            self.save_config()
        except Exception:
            pass
        super().closeEvent(ev)


# ----------------- Entrypoint -----------------------------------------------
def main():
    app = QtWidgets.QApplication(sys.argv)
    win = CSVBucketApp()
    win.show()
    if QT_API == 6:
        sys.exit(app.exec())
    else:
        sys.exit(app.exec_())


if __name__ == "__main__":
    main()
