"""
app.py
======
PDF → Excel Template Extractor

Two modes in one app, switchable via tabs:

  1. BUILD TEMPLATE
     - Open a sample PDF
     - "Auto-detect highlights" picks up yellow markup if present
     - Or draw rectangles with the mouse on the rendered page
     - Name each field, optionally attach a regex / strip-chars rule
     - Save template as .json

  2. EXTRACT
     - Load a template
     - Add PDFs (single / multiple / folder, plus drag-and-drop)
     - Run — produces an Excel file, one row per PDF

Run:
    python app.py
"""

from __future__ import annotations

import os
import sys
import logging
from typing import Optional

import pandas as pd

from PyQt5.QtCore import Qt, QRectF, QPointF, QThread, pyqtSignal, QSize
from PyQt5.QtGui import (
    QPixmap, QPainter, QPen, QColor, QBrush, QFont,
    QDragEnterEvent, QDropEvent,
)
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QTabWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QListWidget, QListWidgetItem,
    QGraphicsView, QGraphicsScene, QGraphicsPixmapItem, QGraphicsRectItem,
    QInputDialog, QMessageBox, QLineEdit, QSpinBox, QProgressBar,
    QPlainTextEdit, QGroupBox, QCheckBox, QSplitter, QFormLayout,
    QTableWidget, QTableWidgetItem, QHeaderView, QStatusBar, QComboBox,
    QToolButton, QSizePolicy,
)

from pdf_engine import (
    Template, TemplateField,
    open_pdf, render_page, page_size,
    extract_rect_text, find_highlight_annotations,
    apply_template_to_many, collect_pdfs,
    auto_suggest_rules,
)

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s [%(levelname)s] %(message)s")


# ----------------------------------------------------------------------
# PDF preview canvas — supports drawing rectangles
# ----------------------------------------------------------------------

class PDFCanvas(QGraphicsView):
    """
    Renders one PDF page and lets the user draw labelled rectangles on it.

    Coordinates round-trip:
        PDF point (x,y)  <->  scene pixel (x*zoom, y*zoom)

    Emits `rect_drawn(rect_in_pdf_points)` when the user finishes a rectangle.
    """

    rect_drawn = pyqtSignal(list)   # [x0, y0, x1, y1] in PDF points

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setScene(QGraphicsScene(self))
        self.setRenderHint(QPainter.Antialiasing)
        self.setRenderHint(QPainter.SmoothPixmapTransform)
        self.setDragMode(QGraphicsView.NoDrag)
        self.setAlignment(Qt.AlignTop | Qt.AlignLeft)

        self._zoom = 2.0
        self._page_pix_item: Optional[QGraphicsPixmapItem] = None
        self._drawing = False
        self._start_pt: Optional[QPointF] = None
        self._live_rect: Optional[QGraphicsRectItem] = None

        # rectangle items keyed by field index for easy redraw
        self._field_items: dict[int, QGraphicsRectItem] = {}

    # ----- Page loading ------------------------------------------------
    def show_page(self, png_bytes: bytes):
        """Replace the current page with a new render."""
        self.scene().clear()
        self._field_items.clear()
        self._page_pix_item = None

        pix = QPixmap()
        pix.loadFromData(png_bytes)
        self._page_pix_item = self.scene().addPixmap(pix)
        self.setSceneRect(0, 0, pix.width(), pix.height())

    def set_zoom(self, zoom: float):
        self._zoom = zoom

    # ----- Drawing rectangles -----------------------------------------
    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton and self._page_pix_item is not None:
            self._drawing = True
            self._start_pt = self.mapToScene(event.pos())
            pen = QPen(QColor(220, 50, 50), 2, Qt.DashLine)
            brush = QBrush(QColor(220, 50, 50, 40))
            self._live_rect = self.scene().addRect(
                QRectF(self._start_pt, self._start_pt), pen, brush
            )
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._drawing and self._live_rect is not None:
            cur = self.mapToScene(event.pos())
            r = QRectF(self._start_pt, cur).normalized()
            self._live_rect.setRect(r)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self._drawing:
            self._drawing = False
            if self._live_rect is not None:
                r = self._live_rect.rect()
                # Remove the live rect — the controller will redraw a labelled one
                self.scene().removeItem(self._live_rect)
                self._live_rect = None

                if r.width() > 4 and r.height() > 4:
                    pdf_rect = self._scene_to_pdf(r)
                    self.rect_drawn.emit(pdf_rect)
        super().mouseReleaseEvent(event)

    # ----- Painting saved fields --------------------------------------
    def draw_field_overlay(self, idx: int, pdf_rect: list, label: str,
                          color: QColor = QColor(34, 139, 230)):
        """Draw (or redraw) a labelled rectangle for a template field."""
        # remove the old one if present
        if idx in self._field_items:
            self.scene().removeItem(self._field_items[idx])
            del self._field_items[idx]

        scene_rect = self._pdf_to_scene(pdf_rect)
        pen = QPen(color, 2)
        brush = QBrush(QColor(color.red(), color.green(), color.blue(), 50))
        item = self.scene().addRect(scene_rect, pen, brush)
        item.setToolTip(label)

        # label text above the rect
        text = self.scene().addText(label)
        text.setDefaultTextColor(color)
        f = QFont()
        f.setBold(True)
        f.setPointSize(10)
        text.setFont(f)
        text.setPos(scene_rect.left(), max(0, scene_rect.top() - 18))

        # group them so removing the rect also removes the label
        item.setData(0, text)   # stash the text item on the rect
        self._field_items[idx] = item

    def clear_overlays(self):
        for idx, item in list(self._field_items.items()):
            text = item.data(0)
            if text is not None:
                self.scene().removeItem(text)
            self.scene().removeItem(item)
        self._field_items.clear()

    # ----- coordinate conversion --------------------------------------
    def _scene_to_pdf(self, r: QRectF) -> list:
        z = self._zoom
        return [r.left() / z, r.top() / z, r.right() / z, r.bottom() / z]

    def _pdf_to_scene(self, r: list) -> QRectF:
        z = self._zoom
        return QRectF(r[0] * z, r[1] * z, (r[2] - r[0]) * z, (r[3] - r[1]) * z)


# ----------------------------------------------------------------------
# Drag-and-drop list widget for the Extract tab
# ----------------------------------------------------------------------

class DropList(QListWidget):
    paths_dropped = pyqtSignal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, e: QDragEnterEvent):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dragMoveEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e: QDropEvent):
        if e.mimeData().hasUrls():
            paths = [u.toLocalFile() for u in e.mimeData().urls()]
            self.paths_dropped.emit(paths)
            e.acceptProposedAction()


# ----------------------------------------------------------------------
# Background extraction worker
# ----------------------------------------------------------------------

class ExtractWorker(QThread):
    progress = pyqtSignal(int, int, str)
    finished_ok = pyqtSignal(list)        # list of result dicts
    failed = pyqtSignal(str)

    def __init__(self, pdfs: list[str], template: Template, parent=None):
        super().__init__(parent)
        self.pdfs = pdfs
        self.template = template

    def run(self):
        try:
            def cb(i, total, name):
                self.progress.emit(i, total, name)
            rows = apply_template_to_many(self.pdfs, self.template, progress_cb=cb)
            self.finished_ok.emit(rows)
        except Exception as e:
            logging.exception("Worker failed")
            self.failed.emit(str(e))


# ======================================================================
# TAB 1: Template Builder
# ======================================================================

class TemplateBuilderTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.doc = None
        self.pdf_path: Optional[str] = None
        self.template = Template(name="Untitled")
        self.current_page = 0
        self.zoom = 2.0

        self._build_ui()

    def _build_ui(self):
        root = QHBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 8)

        # ---- LEFT: PDF canvas ----------------------------------------
        left = QVBoxLayout()
        toolbar = QHBoxLayout()
        self.btn_open = QPushButton("📂  Open Sample PDF…")
        self.btn_prev = QToolButton(); self.btn_prev.setText("◀")
        self.btn_next = QToolButton(); self.btn_next.setText("▶")
        self.page_label = QLabel("Page — / —")
        self.page_label.setMinimumWidth(110)
        self.page_label.setAlignment(Qt.AlignCenter)

        self.zoom_box = QComboBox()
        self.zoom_box.addItems(["100%", "150%", "200%", "300%", "400%"])
        self.zoom_box.setCurrentText("200%")

        toolbar.addWidget(self.btn_open)
        toolbar.addSpacing(15)
        toolbar.addWidget(self.btn_prev)
        toolbar.addWidget(self.page_label)
        toolbar.addWidget(self.btn_next)
        toolbar.addSpacing(15)
        toolbar.addWidget(QLabel("Zoom:"))
        toolbar.addWidget(self.zoom_box)
        toolbar.addStretch()
        left.addLayout(toolbar)

        hint = QLabel(
            "Draw a rectangle around any field you want to extract. "
            "You'll be asked to name it."
        )
        hint.setStyleSheet("color:#555; font-style:italic;")
        left.addWidget(hint)

        self.canvas = PDFCanvas()
        self.canvas.set_zoom(self.zoom)
        self.canvas.rect_drawn.connect(self._on_rect_drawn)
        left.addWidget(self.canvas, 1)

        # ---- RIGHT: template field list ------------------------------
        right = QVBoxLayout()
        tname_row = QHBoxLayout()
        tname_row.addWidget(QLabel("Template name:"))
        self.template_name_edit = QLineEdit("Untitled")
        tname_row.addWidget(self.template_name_edit)
        right.addLayout(tname_row)

        actions = QHBoxLayout()
        self.btn_auto = QPushButton("✨  Auto-detect Highlights")
        self.btn_auto.setToolTip(
            "Find existing yellow highlight annotations in the PDF "
            "and add each as a field."
        )
        self.btn_resuggest = QPushButton("🔄  Re-suggest Rules")
        self.btn_resuggest.setToolTip(
            "Re-run auto-suggestion on all fields. Useful if you've changed "
            "rectangles or want to refresh regex/strip rules from current text."
        )
        actions.addWidget(self.btn_auto)
        actions.addWidget(self.btn_resuggest)
        right.addLayout(actions)

        right.addWidget(QLabel("Fields (double-click to edit, Del to remove):"))

        self.fields_table = QTableWidget(0, 4)
        self.fields_table.setHorizontalHeaderLabels(["Name", "Page", "Regex", "Strip"])
        self.fields_table.horizontalHeader().setStretchLastSection(True)
        self.fields_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.fields_table.setSelectionBehavior(QTableWidget.SelectRows)
        self.fields_table.setEditTriggers(QTableWidget.DoubleClicked
                                          | QTableWidget.EditKeyPressed)
        right.addWidget(self.fields_table, 1)

        row_btns = QHBoxLayout()
        self.btn_remove_field = QPushButton("Remove Selected")
        self.btn_test_field = QPushButton("Test on Current PDF")
        self.btn_clear_fields = QPushButton("Clear All")
        row_btns.addWidget(self.btn_remove_field)
        row_btns.addWidget(self.btn_test_field)
        row_btns.addWidget(self.btn_clear_fields)
        right.addLayout(row_btns)

        right.addWidget(QLabel("Preview (extracted values from current PDF):"))
        self.preview = QPlainTextEdit()
        self.preview.setReadOnly(True)
        self.preview.setMaximumHeight(160)
        right.addWidget(self.preview)

        save_row = QHBoxLayout()
        self.btn_save = QPushButton("💾  Save Template…")
        self.btn_load = QPushButton("📁  Load Template…")
        save_row.addWidget(self.btn_load)
        save_row.addWidget(self.btn_save)
        right.addLayout(save_row)

        # Splitter
        splitter = QSplitter(Qt.Horizontal)
        lw = QWidget(); lw.setLayout(left)
        rw = QWidget(); rw.setLayout(right)
        splitter.addWidget(lw)
        splitter.addWidget(rw)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        root.addWidget(splitter)

        # Wire up
        self.btn_open.clicked.connect(self._open_pdf)
        self.btn_prev.clicked.connect(self._prev_page)
        self.btn_next.clicked.connect(self._next_page)
        self.zoom_box.currentTextChanged.connect(self._change_zoom)
        self.btn_auto.clicked.connect(self._auto_detect)
        self.btn_resuggest.clicked.connect(self._resuggest_rules)
        self.btn_remove_field.clicked.connect(self._remove_selected)
        self.btn_clear_fields.clicked.connect(self._clear_fields)
        self.btn_test_field.clicked.connect(self._refresh_preview)
        self.btn_save.clicked.connect(self._save_template)
        self.btn_load.clicked.connect(self._load_template)
        self.fields_table.itemChanged.connect(self._on_table_edit)

    # ----- PDF navigation ---------------------------------------------
    def _open_pdf(self):
        path, _ = QFileDialog.getOpenFileName(self, "Open sample PDF", "", "PDF (*.pdf)")
        if not path:
            return
        try:
            self.doc = open_pdf(path)
        except Exception as e:
            QMessageBox.critical(self, "Could not open PDF", str(e))
            return
        self.pdf_path = path
        self.current_page = 0
        self._render_current_page()
        self._refresh_overlays()

    def _render_current_page(self):
        if self.doc is None:
            return
        png = render_page(self.doc, self.current_page, zoom=self.zoom)
        self.canvas.set_zoom(self.zoom)
        self.canvas.show_page(png)
        self.page_label.setText(f"Page {self.current_page + 1} / {len(self.doc)}")

    def _prev_page(self):
        if self.doc and self.current_page > 0:
            self.current_page -= 1
            self._render_current_page()
            self._refresh_overlays()

    def _next_page(self):
        if self.doc and self.current_page < len(self.doc) - 1:
            self.current_page += 1
            self._render_current_page()
            self._refresh_overlays()

    def _change_zoom(self, text: str):
        try:
            pct = int(text.rstrip("%"))
            self.zoom = pct / 100.0
        except ValueError:
            return
        self._render_current_page()
        self._refresh_overlays()

    # ----- Drawing -> add field ---------------------------------------
    def _on_rect_drawn(self, pdf_rect: list):
        if self.doc is None:
            return
        # Suggest a name from the extracted text (short, alphanumeric)
        sample = extract_rect_text(self.doc, self.current_page, pdf_rect)
        default = "field_" + str(len(self.template.fields) + 1)
        name, ok = QInputDialog.getText(
            self, "Name this field",
            f'Extracted text: "{sample[:60]}"\n\nField name (Excel column):',
            text=default
        )
        if not ok or not name.strip():
            return

        # Auto-suggest regex + strip rules from the captured text
        suggestion = auto_suggest_rules(sample)

        fld = TemplateField(
            name=name.strip(),
            page=self.current_page,
            rect=pdf_rect,
            regex=suggestion["regex"],
            strip_chars=suggestion["strip_chars"],
        )
        self.template.fields.append(fld)
        self._sync_table()
        self._refresh_overlays()
        self._refresh_preview()

        # Tell the user what was auto-applied (only if something was)
        if suggestion["regex"] or suggestion["strip_chars"]:
            self.statusBar = self.window().statusBar() if self.window() else None
            msg = f'Auto-applied rules for "{name}": {suggestion["reason"]}'
            if self.statusBar:
                self.statusBar.showMessage(msg, 6000)
            self.preview.appendPlainText(f"\n→ {msg}")

    # ----- Auto-detect highlights -------------------------------------
    def _auto_detect(self):
        if self.doc is None:
            QMessageBox.information(self, "No PDF",
                                    "Open a PDF first.")
            return
        hits = find_highlight_annotations(self.doc)
        if not hits:
            QMessageBox.information(self, "No highlights",
                "No highlight or markup annotations were found in this PDF.\n"
                "Draw rectangles manually to mark fields.")
            return

        added = 0
        suggested_count = 0
        for h in hits:
            name = "highlight_" + str(len(self.template.fields) + 1)
            suggestion = auto_suggest_rules(h["text"])
            if suggestion["regex"] or suggestion["strip_chars"]:
                suggested_count += 1
            self.template.fields.append(TemplateField(
                name=name,
                page=h["page"],
                rect=h["rect"],
                regex=suggestion["regex"],
                strip_chars=suggestion["strip_chars"],
            ))
            added += 1
        self._sync_table()
        self._refresh_overlays()
        self._refresh_preview()
        QMessageBox.information(
            self, "Highlights imported",
            f"Added {added} field(s) from PDF annotations.\n"
            f"Auto-applied regex/strip rules to {suggested_count} of them.\n\n"
            "Rename them in the table on the right."
        )

    # ----- Re-suggest rules for existing fields -----------------------
    def _resuggest_rules(self):
        if self.doc is None:
            QMessageBox.information(self, "No PDF", "Open a PDF first.")
            return
        if not self.template.fields:
            QMessageBox.information(self, "No fields", "Add some fields first.")
            return

        if QMessageBox.question(
            self, "Re-suggest rules?",
            "This will overwrite the regex and strip_chars on every field "
            "based on the current PDF's extracted text.\n\nContinue?"
        ) != QMessageBox.Yes:
            return

        updated = 0
        for f in self.template.fields:
            if f.page >= len(self.doc):
                continue
            raw = extract_rect_text(self.doc, f.page, f.rect)
            suggestion = auto_suggest_rules(raw)
            f.regex = suggestion["regex"]
            f.strip_chars = suggestion["strip_chars"]
            if suggestion["regex"] or suggestion["strip_chars"]:
                updated += 1

        self._sync_table()
        self._refresh_preview()
        QMessageBox.information(
            self, "Re-suggested",
            f"Applied auto-suggested rules to {updated} of {len(self.template.fields)} field(s)."
        )

    # ----- Table sync --------------------------------------------------
    def _sync_table(self):
        self.fields_table.blockSignals(True)
        self.fields_table.setRowCount(len(self.template.fields))
        for row, f in enumerate(self.template.fields):
            self.fields_table.setItem(row, 0, QTableWidgetItem(f.name))
            self.fields_table.setItem(row, 1, QTableWidgetItem(str(f.page + 1)))
            self.fields_table.setItem(row, 2, QTableWidgetItem(f.regex))
            self.fields_table.setItem(row, 3, QTableWidgetItem(f.strip_chars))
        self.fields_table.blockSignals(False)

    def _on_table_edit(self, item: QTableWidgetItem):
        row = item.row()
        if row < 0 or row >= len(self.template.fields):
            return
        f = self.template.fields[row]
        col = item.column()
        text = item.text()
        if col == 0:
            f.name = text.strip() or f.name
        elif col == 1:
            try:
                f.page = max(0, int(text) - 1)
            except ValueError:
                pass
        elif col == 2:
            f.regex = text
        elif col == 3:
            f.strip_chars = text
        self._refresh_overlays()
        self._refresh_preview()

    def _remove_selected(self):
        rows = sorted({i.row() for i in self.fields_table.selectedIndexes()}, reverse=True)
        for r in rows:
            if 0 <= r < len(self.template.fields):
                del self.template.fields[r]
        self._sync_table()
        self._refresh_overlays()
        self._refresh_preview()

    def _clear_fields(self):
        if not self.template.fields:
            return
        if QMessageBox.question(self, "Clear all fields?",
                                "Remove every field from the template?") != QMessageBox.Yes:
            return
        self.template.fields.clear()
        self._sync_table()
        self._refresh_overlays()
        self._refresh_preview()

    # ----- Overlay drawing on current page ----------------------------
    def _refresh_overlays(self):
        if self.doc is None:
            return
        self.canvas.clear_overlays()
        for idx, f in enumerate(self.template.fields):
            if f.page == self.current_page:
                self.canvas.draw_field_overlay(idx, f.rect, f.name)

    # ----- Preview extracted values -----------------------------------
    def _refresh_preview(self):
        if self.doc is None or not self.template.fields:
            self.preview.setPlainText("")
            return
        lines = []
        from pdf_engine import _clean_value
        for f in self.template.fields:
            if f.page >= len(self.doc):
                lines.append(f"{f.name:25s} = <page {f.page+1} missing>")
                continue
            raw = extract_rect_text(self.doc, f.page, f.rect)
            val = _clean_value(raw, f.regex, f.strip_chars)
            lines.append(f"{f.name:25s} = {val!r}")
        self.preview.setPlainText("\n".join(lines))

    # ----- Save / load template ---------------------------------------
    def _save_template(self):
        if not self.template.fields:
            QMessageBox.information(self, "Empty template", "Add at least one field first.")
            return
        self.template.name = self.template_name_edit.text().strip() or "Untitled"
        path, _ = QFileDialog.getSaveFileName(
            self, "Save template", f"{self.template.name}.json", "Template (*.json)"
        )
        if not path:
            return
        if not path.lower().endswith(".json"):
            path += ".json"
        try:
            self.template.save(path)
            QMessageBox.information(self, "Saved", f"Template saved to:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Save failed", str(e))

    def _load_template(self):
        path, _ = QFileDialog.getOpenFileName(self, "Load template", "", "Template (*.json)")
        if not path:
            return
        try:
            self.template = Template.load(path)
        except Exception as e:
            QMessageBox.critical(self, "Load failed", str(e))
            return
        self.template_name_edit.setText(self.template.name)
        self._sync_table()
        self._refresh_overlays()
        self._refresh_preview()


# ======================================================================
# TAB 2: Batch Extractor
# ======================================================================

class ExtractTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.template: Optional[Template] = None
        self.input_paths: list[str] = []
        self.worker: Optional[ExtractWorker] = None
        self._build_ui()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # Template -----------------------------------------------------
        tbox = QGroupBox("1.  Template")
        tlayout = QHBoxLayout(tbox)
        self.template_label = QLabel("No template loaded.")
        self.template_label.setStyleSheet("color:#777;")
        self.btn_load_template = QPushButton("Load Template…")
        tlayout.addWidget(self.template_label, 1)
        tlayout.addWidget(self.btn_load_template)
        root.addWidget(tbox)

        # Inputs -------------------------------------------------------
        ibox = QGroupBox("2.  Input PDFs")
        ilayout = QVBoxLayout(ibox)

        btns = QHBoxLayout()
        self.btn_add_one = QPushButton("Add Single PDF…")
        self.btn_add_many = QPushButton("Add Multiple PDFs…")
        self.btn_add_folder = QPushButton("Add Folder (recursive)…")
        self.btn_clear = QPushButton("Clear")
        for b in (self.btn_add_one, self.btn_add_many, self.btn_add_folder, self.btn_clear):
            btns.addWidget(b)
        btns.addStretch()
        ilayout.addLayout(btns)

        self.list_widget = DropList()
        self.list_widget.setSelectionMode(QListWidget.ExtendedSelection)
        self.list_widget.paths_dropped.connect(self._add_paths)
        ilayout.addWidget(self.list_widget)

        hint = QLabel("Drag & drop PDFs or folders onto the list above.")
        hint.setStyleSheet("color:#888; font-style:italic;")
        ilayout.addWidget(hint)
        root.addWidget(ibox, 1)

        # Output -------------------------------------------------------
        obox = QGroupBox("3.  Output")
        ohbox = QHBoxLayout(obox)
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("Choose output .xlsx…")
        self.btn_browse_out = QPushButton("Browse…")
        self.append_check = QCheckBox("Append to existing")
        self.append_check.setChecked(True)
        ohbox.addWidget(self.output_edit, 1)
        ohbox.addWidget(self.btn_browse_out)
        ohbox.addWidget(self.append_check)
        root.addWidget(obox)

        # Run + progress ----------------------------------------------
        run_row = QHBoxLayout()
        self.btn_run = QPushButton("▶  Run Extraction")
        self.btn_run.setMinimumHeight(38)
        self.btn_run.setStyleSheet(
            "QPushButton { background:#16a34a; color:white; font-weight:bold; border-radius:6px; }"
            "QPushButton:hover { background:#15803d; }"
            "QPushButton:disabled { background:#9ca3af; }"
        )
        self.progress = QProgressBar()
        self.progress.setFormat("%v / %m  —  %p%")
        run_row.addWidget(self.btn_run)
        run_row.addWidget(self.progress, 1)
        root.addLayout(run_row)

        # Log ----------------------------------------------------------
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(2000)
        f = QFont("Menlo, Consolas, monospace"); f.setStyleHint(QFont.Monospace)
        self.log.setFont(f)
        root.addWidget(self.log, 1)

        # Wire up
        self.btn_load_template.clicked.connect(self._load_template)
        self.btn_add_one.clicked.connect(self._add_single)
        self.btn_add_many.clicked.connect(self._add_multiple)
        self.btn_add_folder.clicked.connect(self._add_folder)
        self.btn_clear.clicked.connect(self._clear)
        self.btn_browse_out.clicked.connect(self._browse_output)
        self.btn_run.clicked.connect(self._run)

    # ----- template ---------------------------------------------------
    def _load_template(self):
        path, _ = QFileDialog.getOpenFileName(self, "Load template", "", "Template (*.json)")
        if not path:
            return
        try:
            self.template = Template.load(path)
        except Exception as e:
            QMessageBox.critical(self, "Load failed", str(e))
            return
        self.template_label.setText(
            f"<b>{self.template.name}</b> — {len(self.template.fields)} field(s) from {os.path.basename(path)}"
        )
        self.template_label.setStyleSheet("color:#111;")

    def set_template(self, tmpl: Template, source_hint: str = "current builder"):
        """Allow the builder tab to push a freshly-saved template here."""
        self.template = tmpl
        self.template_label.setText(
            f"<b>{tmpl.name}</b> — {len(tmpl.fields)} field(s) from {source_hint}"
        )
        self.template_label.setStyleSheet("color:#111;")

    # ----- inputs -----------------------------------------------------
    def _add_paths(self, paths: list[str]):
        accepted = [p for p in paths if os.path.isdir(p) or p.lower().endswith(".pdf")]
        for p in accepted:
            if p not in self.input_paths:
                self.input_paths.append(p)
                item = QListWidgetItem(p)
                item.setToolTip(p)
                self.list_widget.addItem(item)
        self._update_status()

    def _add_single(self):
        p, _ = QFileDialog.getOpenFileName(self, "Add PDF", "", "PDF (*.pdf)")
        if p:
            self._add_paths([p])

    def _add_multiple(self):
        ps, _ = QFileDialog.getOpenFileNames(self, "Add PDFs", "", "PDF (*.pdf)")
        if ps:
            self._add_paths(ps)

    def _add_folder(self):
        p = QFileDialog.getExistingDirectory(self, "Add folder")
        if p:
            self._add_paths([p])

    def _clear(self):
        self.input_paths.clear()
        self.list_widget.clear()
        self._update_status()

    def _update_status(self):
        pdfs = collect_pdfs(self.input_paths, recursive=True)
        self.log.appendPlainText(f"{len(pdfs)} PDF(s) queued.")

    # ----- output -----------------------------------------------------
    def _browse_output(self):
        p, _ = QFileDialog.getSaveFileName(self, "Save Excel as", "extracted.xlsx",
                                           "Excel (*.xlsx)")
        if p:
            if not p.lower().endswith(".xlsx"):
                p += ".xlsx"
            self.output_edit.setText(p)

    # ----- run --------------------------------------------------------
    def _run(self):
        if self.template is None or not self.template.fields:
            QMessageBox.warning(self, "No template", "Load a template with at least one field.")
            return
        if not self.input_paths:
            QMessageBox.warning(self, "No input", "Add at least one PDF or folder.")
            return
        out = self.output_edit.text().strip()
        if not out:
            QMessageBox.warning(self, "No output", "Choose an output Excel file.")
            return

        pdfs = collect_pdfs(self.input_paths, recursive=True)
        if not pdfs:
            QMessageBox.warning(self, "No PDFs", "Selected paths contain no PDF files.")
            return

        self._set_running(True)
        self.progress.setMaximum(len(pdfs)); self.progress.setValue(0)
        self.log.appendPlainText(f"Starting extraction on {len(pdfs)} PDF(s)…")

        self._output_path = out
        self._append = self.append_check.isChecked()

        self.worker = ExtractWorker(pdfs, self.template)
        self.worker.progress.connect(self._on_progress)
        self.worker.finished_ok.connect(self._on_done)
        self.worker.failed.connect(self._on_failed)
        self.worker.start()

    def _on_progress(self, i, total, name):
        self.progress.setMaximum(total)
        self.progress.setValue(i)
        self.log.appendPlainText(f"  [{i}/{total}] {name}")

    def _on_done(self, rows: list):
        try:
            df = pd.DataFrame(rows)
            # Put PDF file first
            if "__pdf_file__" in df.columns:
                cols = ["__pdf_file__"] + [c for c in df.columns if c != "__pdf_file__"]
                df = df[cols]
                df = df.rename(columns={"__pdf_file__": "PDF File"})

            if self._append and os.path.exists(self._output_path):
                try:
                    existing = pd.read_excel(self._output_path)
                    # align columns
                    for c in df.columns:
                        if c not in existing.columns:
                            existing[c] = ""
                    for c in existing.columns:
                        if c not in df.columns:
                            df[c] = ""
                    df = df[existing.columns.tolist()]
                    df = pd.concat([existing, df], ignore_index=True)
                except Exception as e:
                    self.log.appendPlainText(f"  (could not append, overwriting: {e})")

            df.to_excel(self._output_path, index=False)
            self.log.appendPlainText(f"✓ Saved {len(rows)} row(s) → {self._output_path}")
            QMessageBox.information(self, "Done",
                f"Extracted {len(rows)} PDF(s) → {self._output_path}")
        except Exception as e:
            QMessageBox.critical(self, "Save failed", str(e))
        finally:
            self._set_running(False)

    def _on_failed(self, err: str):
        self.log.appendPlainText(f"ERROR: {err}")
        QMessageBox.critical(self, "Extraction failed", err)
        self._set_running(False)

    def _set_running(self, running: bool):
        self.btn_run.setEnabled(not running)
        self.btn_add_one.setEnabled(not running)
        self.btn_add_many.setEnabled(not running)
        self.btn_add_folder.setEnabled(not running)
        self.btn_clear.setEnabled(not running)
        self.btn_load_template.setEnabled(not running)
        self.btn_browse_out.setEnabled(not running)


# ======================================================================
# Main window
# ======================================================================

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PDF → Excel — Template Extractor")
        self.resize(1300, 850)

        tabs = QTabWidget()
        self.builder = TemplateBuilderTab()
        self.extractor = ExtractTab()

        tabs.addTab(self.builder, "1.  Build Template")
        tabs.addTab(self.extractor, "2.  Extract to Excel")
        self.setCentralWidget(tabs)

        # Convenience: after saving template in builder, push it into extractor
        self.builder.btn_save.clicked.connect(self._push_to_extractor)

        self.setStatusBar(QStatusBar())
        self.statusBar().showMessage(
            "Step 1 — build a template from a sample PDF.   "
            "Step 2 — apply it to one or many PDFs."
        )

    def _push_to_extractor(self):
        if self.builder.template.fields:
            # The save dialog may have been cancelled; that's fine —
            # we still propagate the in-memory template for one-shot use.
            self.extractor.set_template(
                self.builder.template,
                source_hint="builder (unsaved)"
                if not self.builder.template_name_edit.text() else "builder",
            )


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    w = MainWindow()
    w.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
