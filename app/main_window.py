import base64
import io
import json
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF
from docx import Document as DocxDocument
from docx.shared import Inches, Pt
from PIL import Image
from pptx import Presentation
from PySide6.QtCore import QPointF, QRectF, QSize, Qt, Signal
from PySide6.QtGui import (
    QAction,
    QColor,
    QFont,
    QImage,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QColorDialog,
    QComboBox,
    QFileDialog,
    QFontComboBox,
    QInputDialog,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QStatusBar,
    QToolBar,
    QVBoxLayout,
    QWidget,
)

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}


@dataclass
class PageRecord:
    """Represents a single logical page in the active PDFfiq workspace."""
    page_uid: str
    source_id: str
    source_page_index: int
    display_name: str
    annotations: List[Dict[str, Any]] = field(default_factory=list)


class PDFCanvas(QWidget):
    """Interactive PDF page renderer supporting pan/select, pen, highlighter, text, and images."""

    annotation_selected = Signal(object)
    page_modified = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.StrongFocus)

        self.base_pixmap: Optional[QPixmap] = None
        self.zoom: float = 1.25
        self.page_width_pt: float = 595.0
        self.page_height_pt: float = 842.0

        self.tool_mode: str = "select"
        self.stroke_color: QColor = QColor("#E53935")
        self.highlight_color: QColor = QColor("#FFEB3B")
        self.text_color: QColor = QColor("#111111")
        self.stroke_width: int = 3
        self.font_family: str = "Arial"
        self.font_size: int = 16
        self.font_bold: bool = False
        self.font_italic: bool = False

        self.annotations: List[Dict[str, Any]] = []
        self.selected_id: Optional[str] = None
        self._active_stroke: Optional[Dict[str, Any]] = None
        self._dragging_item: bool = False
        self._drag_offset_pt: QPointF = QPointF(0, 0)
        self._image_cache: Dict[str, QPixmap] = {}

    def set_page_content(
        self,
        pixmap: Optional[QPixmap],
        width_pt: float,
        height_pt: float,
        zoom: float,
        annotations: List[Dict[str, Any]],
    ) -> None:
        self.base_pixmap = pixmap
        self.page_width_pt = max(1.0, width_pt)
        self.page_height_pt = max(1.0, height_pt)
        self.zoom = zoom
        self.annotations = annotations
        self.selected_id = None
        self._active_stroke = None
        if self.base_pixmap is not None:
            self.setFixedSize(self.base_pixmap.size())
        else:
            self.setFixedSize(QSize(600, 800))
        self.update()

    def _to_pdf_pt(self, widget_pos: QPointF) -> QPointF:
        return QPointF(widget_pos.x() / self.zoom, widget_pos.y() / self.zoom)

    def _to_widget_px(self, pdf_pt: QPointF) -> QPointF:
        return QPointF(pdf_pt.x() * self.zoom, pdf_pt.y() * self.zoom)

    def _get_cached_pixmap(self, ann: Dict[str, Any]) -> Optional[QPixmap]:
        ann_id = ann.get("id", "")
        if ann_id in self._image_cache:
            return self._image_cache[ann_id]
        b64_data = ann.get("image_b64", "")
        if not b64_data:
            return None
        raw = base64.b64decode(b64_data)
        pix = QPixmap()
        if pix.loadFromData(raw):
            self._image_cache[ann_id] = pix
            return pix
        return None

    def _item_bounds_pt(self, ann: Dict[str, Any]) -> QRectF:
        atype = ann.get("type")
        if atype in ("pen", "highlight"):
            pts = ann.get("points", [])
            if not pts:
                return QRectF()
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            pad = max(6.0, float(ann.get("width", 3)))
            return QRectF(
                min(xs) - pad,
                min(ys) - pad,
                (max(xs) - min(xs)) + pad * 2,
                (max(ys) - min(ys)) + pad * 2,
            )
        if atype == "text":
            x = float(ann.get("x", 50))
            y = float(ann.get("y", 50))
            text = ann.get("text", "")
            fsize = float(ann.get("font_size", 16))
            lines = text.splitlines() or [""]
            max_chars = max(len(line) for line in lines)
            est_w = max(40.0, max_chars * fsize * 0.6)
            est_h = max(22.0, len(lines) * fsize * 1.35)
            return QRectF(x, y, est_w, est_h)
        if atype == "image":
            return QRectF(
                float(ann.get("x", 50)),
                float(ann.get("y", 50)),
                float(ann.get("width", 150)),
                float(ann.get("height", 150)),
            )
        return QRectF()

    def hit_test(self, pt: QPointF) -> Optional[Dict[str, Any]]:
        for ann in reversed(self.annotations):
            if self._item_bounds_pt(ann).contains(pt):
                return ann
        return None

    def get_selected_annotation(self) -> Optional[Dict[str, Any]]:
        if not self.selected_id:
            return None
        for ann in self.annotations:
            if ann.get("id") == self.selected_id:
                return ann
        return None

    def delete_selected(self) -> bool:
        if not self.selected_id:
            return False
        before = len(self.annotations)
        self.annotations[:] = [a for a in self.annotations if a.get("id") != self.selected_id]
        self._image_cache.pop(self.selected_id, None)
        self.selected_id = None
        self.annotation_selected.emit(None)
        if len(self.annotations) != before:
            self.page_modified.emit()
            self.update()
            return True
        return False

    def mousePressEvent(self, event) -> None:
        if self.base_pixmap is None or event.button() != Qt.LeftButton:
            return
        pt = self._to_pdf_pt(event.position())

        if self.tool_mode == "select":
            hit = self.hit_test(pt)
            if hit is not None:
                self.selected_id = hit["id"]
                self.annotation_selected.emit(hit)
                if hit["type"] in ("text", "image"):
                    self._dragging_item = True
                    self._drag_offset_pt = QPointF(pt.x() - hit["x"], pt.y() - hit["y"])
            else:
                self.selected_id = None
                self.annotation_selected.emit(None)
            self.update()
            return

        if self.tool_mode in ("pen", "highlight"):
            is_hi = self.tool_mode == "highlight"
            color = self.highlight_color.name() if is_hi else self.stroke_color.name()
            width = max(12, self.stroke_width * 4) if is_hi else self.stroke_width
            stroke = {
                "id": uuid.uuid4().hex,
                "type": self.tool_mode,
                "points": [[pt.x(), pt.y()]],
                "color": color,
                "width": width,
                "opacity": 0.35 if is_hi else 1.0,
            }
            self.annotations.append(stroke)
            self._active_stroke = stroke
            self.selected_id = stroke["id"]
            self.annotation_selected.emit(stroke)
            self.update()
            return

        if self.tool_mode == "text":
            text_val, ok = QInputDialog.getMultiLineText(
                self, "Insert Text", "Enter text to place on page:"
            )
            if ok and text_val.strip():
                item = {
                    "id": uuid.uuid4().hex,
                    "type": "text",
                    "x": pt.x(),
                    "y": pt.y(),
                    "text": text_val,
                    "font_family": self.font_family,
                    "font_size": self.font_size,
                    "bold": self.font_bold,
                    "italic": self.font_italic,
                    "color": self.text_color.name(),
                }
                self.annotations.append(item)
                self.selected_id = item["id"]
                self.annotation_selected.emit(item)
                self.page_modified.emit()
                self.update()
            return

    def mouseDoubleClickEvent(self, event) -> None:
        if self.base_pixmap is None or event.button() != Qt.LeftButton:
            return
        pt = self._to_pdf_pt(event.position())
        hit = self.hit_test(pt)
        if hit and hit.get("type") == "text":
            new_text, ok = QInputDialog.getMultiLineText(
                self, "Edit Text", "Update text:", hit.get("text", "")
            )
            if ok and new_text.strip():
                hit["text"] = new_text
                self.page_modified.emit()
                self.update()

    def mouseMoveEvent(self, event) -> None:
        if self.base_pixmap is None:
            return
        pt = self._to_pdf_pt(event.position())

        if self._active_stroke is not None:
            self._active_stroke["points"].append([pt.x(), pt.y()])
            self.update()
            return

        if self._dragging_item and self.selected_id:
            ann = self.get_selected_annotation()
            if ann and ann["type"] in ("text", "image"):
                ann["x"] = max(0.0, pt.x() - self._drag_offset_pt.x())
                ann["y"] = max(0.0, pt.y() - self._drag_offset_pt.y())
                self.update()

    def mouseReleaseEvent(self, event) -> None:
        if self._active_stroke is not None:
            self._active_stroke = None
            self.page_modified.emit()
            self.update()
        if self._dragging_item:
            self._dragging_item = False
            self.page_modified.emit()
            self.update()

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            if self.delete_selected():
                return
        super().keyPressEvent(event)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)

        if self.base_pixmap is None:
            painter.fillRect(self.rect(), QColor("#F3F4F6"))
            painter.setPen(QColor("#6B7280"))
            painter.drawText(
                self.rect(),
                Qt.AlignCenter,
                "Import PDFs or Images, or open a .pdffiq workspace to begin.",
            )
            return

        painter.drawPixmap(0, 0, self.base_pixmap)

        for ann in self.annotations:
            atype = ann.get("type")
            if atype in ("pen", "highlight"):
                pts = ann.get("points", [])
                if len(pts) < 1:
                    continue
                color = QColor(ann.get("color", "#E53935"))
                color.setAlphaF(float(ann.get("opacity", 1.0)))
                pen = QPen(
                    color,
                    float(ann.get("width", 3)) * self.zoom,
                    Qt.SolidLine,
                    Qt.RoundCap,
                    Qt.RoundJoin,
                )
                painter.setPen(pen)
                if len(pts) == 1:
                    p0 = self._to_widget_px(QPointF(pts[0][0], pts[0][1]))
                    painter.drawPoint(p0)
                else:
                    path = QPainterPath()
                    start = self._to_widget_px(QPointF(pts[0][0], pts[0][1]))
                    path.moveTo(start)
                    for raw_pt in pts[1:]:
                        path.lineTo(self._to_widget_px(QPointF(raw_pt[0], raw_pt[1])))
                    painter.drawPath(path)

            elif atype == "text":
                font = QFont(
                    ann.get("font_family", "Arial"),
                    max(6, int(round(float(ann.get("font_size", 16)) * self.zoom))),
                )
                font.setBold(bool(ann.get("bold", False)))
                font.setItalic(bool(ann.get("italic", False)))
                painter.setFont(font)
                painter.setPen(QColor(ann.get("color", "#111111")))
                pos = self._to_widget_px(QPointF(float(ann.get("x", 50)), float(ann.get("y", 50))))
                line_height = float(ann.get("font_size", 16)) * 1.3 * self.zoom
                for idx, line in enumerate(ann.get("text", "").splitlines()):
                    painter.drawText(
                        QPointF(pos.x(), pos.y() + (idx + 1) * line_height * 0.85),
                        line,
                    )

            elif atype == "image":
                pix = self._get_cached_pixmap(ann)
                if pix is not None:
                    rect_pt = self._item_bounds_pt(ann)
                    target = QRectF(
                        rect_pt.x() * self.zoom,
                        rect_pt.y() * self.zoom,
                        rect_pt.width() * self.zoom,
                        rect_pt.height() * self.zoom,
                    )
                    painter.drawPixmap(target.toRect(), pix)

            if ann.get("id") == self.selected_id:
                b_pt = self._item_bounds_pt(ann)
                sel_rect = QRectF(
                    b_pt.x() * self.zoom,
                    b_pt.y() * self.zoom,
                    b_pt.width() * self.zoom,
                    b_pt.height() * self.zoom,
                )
                sel_pen = QPen(QColor("#2563EB"), 1.5, Qt.DashLine)
                painter.setPen(sel_pen)
                painter.setBrush(Qt.NoBrush)
                painter.drawRect(sel_rect)


class MainWindow(QMainWindow):
    """Main desktop window for PDFfiq."""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("PDFfiq – Local PDF Editor & Converter")
        self.resize(1360, 860)

        self.temp_dir = Path(tempfile.mkdtemp(prefix="pdffiq_session_"))
        self.source_pdfs: Dict[str, Path] = {}
        self.open_docs: Dict[str, fitz.Document] = {}
        self.pages: List[PageRecord] = []
        self.current_page_index: int = -1
        self.current_project_path: Optional[Path] = None
        self.is_dirty: bool = False

        self._apply_modern_style()
        self._build_ui()
        self._update_status("Ready. Import PDFs or images, or open a .pdffiq workspace.")

    def closeEvent(self, event) -> None:
        if self.is_dirty:
            reply = QMessageBox.question(
                self,
                "Unsaved Changes",
                "You have unsaved changes in your PDFfiq workspace. Exit anyway?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if reply != QMessageBox.Yes:
                event.ignore()
                return
        self._close_all_docs()
        shutil.rmtree(self.temp_dir, ignore_errors=True)
        event.accept()

    def _close_all_docs(self) -> None:
        for doc in self.open_docs.values():
            try:
                doc.close()
            except Exception:
                pass
        self.open_docs.clear()

    def _apply_modern_style(self) -> None:
        self.setStyleSheet(
            """
            QMainWindow {
                background-color: #F8FAFC;
            }
            QToolBar {
                background-color: #FFFFFF;
                border-bottom: 1px solid #E2E8F0;
                spacing: 6px;
                padding: 6px 10px;
            }
            QToolButton {
                background-color: transparent;
                border: 1px solid transparent;
                border-radius: 6px;
                padding: 5px 9px;
                color: #1E293B;
                font-size: 13px;
            }
            QToolButton:hover {
                background-color: #F1F5F9;
                border-color: #CBD5E1;
            }
            QToolButton:checked {
                background-color: #DBEAFE;
                border-color: #3B82F6;
                color: #1D4ED8;
                font-weight: 600;
            }
            QListWidget {
                background-color: #FFFFFF;
                border: 1px solid #E2E8F0;
                border-radius: 8px;
                padding: 6px;
                outline: none;
            }
            QListWidget::item {
                padding: 8px 10px;
                margin-bottom: 4px;
                border-radius: 6px;
                color: #1E293B;
            }
            QListWidget::item:selected {
                background-color: #2563EB;
                color: #FFFFFF;
            }
            QScrollArea {
                border: none;
                background-color: #E2E8F0;
            }
            QStatusBar {
                background-color: #FFFFFF;
                border-top: 1px solid #E2E8F0;
                color: #475569;
            }
            """
        )

    def _build_ui(self) -> None:
        main_tb = QToolBar("Primary Tools", self)
        main_tb.setMovable(False)
        self.addToolBar(Qt.TopToolBarArea, main_tb)

        act_import = QAction("Import PDFs / Images", self)
        act_import.triggered.connect(self.import_files)
        main_tb.addAction(act_import)

        act_open_proj = QAction("Open Project", self)
        act_open_proj.triggered.connect(self.open_project)
        main_tb.addAction(act_open_proj)

        act_save_proj = QAction("Save Project (.pdffiq)", self)
        act_save_proj.triggered.connect(self.save_project)
        main_tb.addAction(act_save_proj)

        main_tb.addSeparator()

        act_scissors = QAction("✂ Remove Page", self)
        act_scissors.setToolTip("Delete the currently selected page")
        act_scissors.triggered.connect(self.remove_selected_page)
        main_tb.addAction(act_scissors)

        main_tb.addSeparator()

        self.act_select = QAction("Select / Move", self)
        self.act_select.setCheckable(True)
        self.act_select.setChecked(True)
        self.act_select.triggered.connect(lambda: self._set_tool("select"))
        main_tb.addAction(self.act_select)

        self.act_pen = QAction("Pen", self)
        self.act_pen.setCheckable(True)
        self.act_pen.triggered.connect(lambda: self._set_tool("pen"))
        main_tb.addAction(self.act_pen)

        self.act_highlight = QAction("Highlighter", self)
        self.act_highlight.setCheckable(True)
        self.act_highlight.triggered.connect(lambda: self._set_tool("highlight"))
        main_tb.addAction(self.act_highlight)

        self.act_text = QAction("Insert Text", self)
        self.act_text.setCheckable(True)
        self.act_text.triggered.connect(lambda: self._set_tool("text"))
        main_tb.addAction(self.act_text)

        act_image = QAction("Insert Image", self)
        act_image.triggered.connect(self.insert_image_dialog)
        main_tb.addAction(act_image)

        act_del_ann = QAction("Delete Selection", self)
        act_del_ann.triggered.connect(self.delete_selected_annotation)
        main_tb.addAction(act_del_ann)

        main_tb.addSeparator()

        act_zoom_out = QAction("Zoom -", self)
        act_zoom_out.triggered.connect(lambda: self.adjust_zoom(-0.2))
        main_tb.addAction(act_zoom_out)

        self.zoom_label = QLabel(" 125% ")
        main_tb.addWidget(self.zoom_label)

        act_zoom_in = QAction("Zoom +", self)
        act_zoom_in.triggered.connect(lambda: self.adjust_zoom(0.2))
        main_tb.addAction(act_zoom_in)

        self.addToolBarBreak(Qt.TopToolBarArea)
        fmt_tb = QToolBar("Formatting & Export", self)
        fmt_tb.setMovable(False)
        self.addToolBar(Qt.TopToolBarArea, fmt_tb)

        fmt_tb.addWidget(QLabel("Font: "))
        self.font_combo = QFontComboBox(self)
        self.font_combo.setCurrentFont(QFont("Arial"))
        self.font_combo.currentFontChanged.connect(self._on_font_changed)
        fmt_tb.addWidget(self.font_combo)

        fmt_tb.addWidget(QLabel(" Size: "))
        self.font_size_spin = QSpinBox(self)
        self.font_size_spin.setRange(6, 96)
        self.font_size_spin.setValue(16)
        self.font_size_spin.valueChanged.connect(self._on_font_size_changed)
        fmt_tb.addWidget(self.font_size_spin)

        self.act_bold = QAction("B", self)
        self.act_bold.setCheckable(True)
        bold_font = QFont()
        bold_font.setBold(True)
        self.act_bold.setFont(bold_font)
        self.act_bold.triggered.connect(self._on_bold_toggled)
        fmt_tb.addAction(self.act_bold)

        self.act_italic = QAction("I", self)
        self.act_italic.setCheckable(True)
        italic_font = QFont()
        italic_font.setItalic(True)
        self.act_italic.setFont(italic_font)
        self.act_italic.triggered.connect(self._on_italic_toggled)
        fmt_tb.addAction(self.act_italic)

        fmt_tb.addSeparator()

        act_color = QAction("Color", self)
        act_color.triggered.connect(self._choose_color)
        fmt_tb.addAction(act_color)

        fmt_tb.addWidget(QLabel(" Thickness: "))
        self.thickness_spin = QSpinBox(self)
        self.thickness_spin.setRange(1, 30)
        self.thickness_spin.setValue(3)
        self.thickness_spin.valueChanged.connect(self._on_thickness_changed)
        fmt_tb.addWidget(self.thickness_spin)

        fmt_tb.addSeparator()

        fmt_tb.addWidget(QLabel(" Export as: "))
        self.export_combo = QComboBox(self)
        self.export_combo.addItems(["PDF", "DOCX", "DOC (LibreOffice)", "PPTX", "PNG", "JPG"])
        fmt_tb.addWidget(self.export_combo)

        act_export = QAction("Export", self)
        act_export.triggered.connect(self.export_document)
        fmt_tb.addAction(act_export)

        splitter = QSplitter(Qt.Horizontal, self)
        self.setCentralWidget(splitter)

        sidebar_container = QWidget(splitter)
        sidebar_layout = QVBoxLayout(sidebar_container)
        sidebar_layout.setContentsMargins(10, 10, 6, 10)

        sidebar_header = QLabel("Pages (Drag to Reorder)")
        sidebar_header.setStyleSheet("font-weight: 600; color: #334155; font-size: 13px;")
        sidebar_layout.addWidget(sidebar_header)

        self.page_list = QListWidget(sidebar_container)
        self.page_list.setDragDropMode(QAbstractItemView.InternalMove)
        self.page_list.setDefaultDropAction(Qt.MoveAction)
        self.page_list.currentRowChanged.connect(self._on_page_selected)
        self.page_list.model().rowsMoved.connect(self._on_pages_reordered)
        sidebar_layout.addWidget(self.page_list)

        self.canvas = PDFCanvas(self)
        self.canvas.annotation_selected.connect(self._on_annotation_selected)
        self.canvas.page_modified.connect(self._mark_dirty)

        self.scroll_area = QScrollArea(splitter)
        self.scroll_area.setWidgetResizable(False)
        self.scroll_area.setAlignment(Qt.AlignCenter)
        self.scroll_area.setWidget(self.canvas)

        splitter.addWidget(sidebar_container)
        splitter.addWidget(self.scroll_area)
        splitter.setSizes([260, 1100])

        self.status_bar = QStatusBar(self)
        self.setStatusBar(self.status_bar)

    def _mark_dirty(self) -> None:
        self.is_dirty = True
        title = "PDFfiq – Local PDF Editor & Converter *"
        if self.current_project_path:
            title = f"PDFfiq – {self.current_project_path.name} *"
        self.setWindowTitle(title)

    def _update_status(self, message: str) -> None:
        self.status_bar.showMessage(message)

    def _set_tool(self, tool_name: str) -> None:
        self.canvas.tool_mode = tool_name
        self.act_select.setChecked(tool_name == "select")
        self.act_pen.setChecked(tool_name == "pen")
        self.act_highlight.setChecked(tool_name == "highlight")
        self.act_text.setChecked(tool_name == "text")

        hints = {
            "select": "Select mode: Click to select objects, drag text/images to move, double-click text to edit.",
            "pen": "Pen mode: Click and drag on the page to draw freehand.",
            "highlight": "Highlighter mode: Click and drag to apply transparent highlight strokes.",
            "text": "Text mode: Click anywhere on the page to insert formatted text.",
        }
        self._update_status(hints.get(tool_name, ""))

    def _on_font_changed(self, font: QFont) -> None:
        self.canvas.font_family = font.family()
        ann = self.canvas.get_selected_annotation()
        if ann and ann.get("type") == "text":
            ann["font_family"] = font.family()
            self._mark_dirty()
            self.canvas.update()

    def _on_font_size_changed(self, size: int) -> None:
        self.canvas.font_size = size
        ann = self.canvas.get_selected_annotation()
        if ann and ann.get("type") == "text":
            ann["font_size"] = size
            self._mark_dirty()
            self.canvas.update()

    def _on_bold_toggled(self, checked: bool) -> None:
        self.canvas.font_bold = checked
        ann = self.canvas.get_selected_annotation()
        if ann and ann.get("type") == "text":
            ann["bold"] = checked
            self._mark_dirty()
            self.canvas.update()

    def _on_italic_toggled(self, checked: bool) -> None:
        self.canvas.font_italic = checked
        ann = self.canvas.get_selected_annotation()
        if ann and ann.get("type") == "text":
            ann["italic"] = checked
            self._mark_dirty()
            self.canvas.update()

    def _on_thickness_changed(self, val: int) -> None:
        self.canvas.stroke_width = val
        ann = self.canvas.get_selected_annotation()
        if ann and ann.get("type") in ("pen", "highlight"):
            ann["width"] = val * 4 if ann["type"] == "highlight" else val
            self._mark_dirty()
            self.canvas.update()

    def _choose_color(self) -> None:
        initial = self.canvas.stroke_color
        if self.canvas.tool_mode == "highlight":
            initial = self.canvas.highlight_color
        elif self.canvas.tool_mode == "text":
            initial = self.canvas.text_color

        chosen = QColorDialog.getColor(initial, self, "Choose Color")
        if not chosen.isValid():
            return

        if self.canvas.tool_mode == "highlight":
            self.canvas.highlight_color = chosen
        elif self.canvas.tool_mode == "text":
            self.canvas.text_color = chosen
        else:
            self.canvas.stroke_color = chosen
            self.canvas.text_color = chosen

        ann = self.canvas.get_selected_annotation()
        if ann is not None:
            ann["color"] = chosen.name()
            self._mark_dirty()
            self.canvas.update()

    def _on_annotation_selected(self, ann: Optional[Dict[str, Any]]) -> None:
        if not ann:
            return
        if ann.get("type") == "text":
            self.font_combo.blockSignals(True)
            self.font_combo.setCurrentFont(QFont(ann.get("font_family", "Arial")))
            self.font_combo.blockSignals(False)

            self.font_size_spin.blockSignals(True)
            self.font_size_spin.setValue(int(ann.get("font_size", 16)))
            self.font_size_spin.blockSignals(False)

            self.act_bold.setChecked(bool(ann.get("bold", False)))
            self.act_italic.setChecked(bool(ann.get("italic", False)))

    def import_files(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Import PDFs or Images",
            "",
            "PDF & Image Files (*.pdf *.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff);;PDF Files (*.pdf);;Images (*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff)",
        )
        if not files:
            return

        added_pages = 0
        for file_str in files:
            src_path = Path(file_str)
            if not src_path.exists():
                continue

            source_id = uuid.uuid4().hex
            cached_pdf = self.temp_dir / f"{source_id}.pdf"
            ext = src_path.suffix.lower()

            try:
                if ext in IMAGE_EXTENSIONS:
                    with fitz.open(str(src_path)) as img_doc:
                        pdf_bytes = img_doc.convert_to_pdf()
                    cached_pdf.write_bytes(pdf_bytes)
                else:
                    shutil.copy2(src_path, cached_pdf)

                doc = fitz.open(str(cached_pdf))
            except Exception as exc:
                QMessageBox.warning(self, "Import Error", f"Could not open {src_path.name}:\n{exc}")
                continue

            self.source_pdfs[source_id] = cached_pdf
            self.open_docs[source_id] = doc

            for idx in range(len(doc)):
                label = (
                    f"{src_path.stem} (Image)"
                    if ext in IMAGE_EXTENSIONS
                    else f"{src_path.stem} – Page {idx + 1}"
                )
                rec = PageRecord(
                    page_uid=uuid.uuid4().hex,
                    source_id=source_id,
                    source_page_index=idx,
                    display_name=label,
                )
                self.pages.append(rec)
                added_pages += 1

        if added_pages > 0:
            self._refresh_page_list(select_row=max(0, self.current_page_index))
            self._mark_dirty()
            self._update_status(f"Imported {added_pages} page(s). Total pages: {len(self.pages)}.")

    def _refresh_page_list(self, select_row: int = 0) -> None:
        self.page_list.blockSignals(True)
        self.page_list.clear()
        for idx, page in enumerate(self.pages):
            item = QListWidgetItem(f"{idx + 1}. {page.display_name}")
            item.setData(Qt.UserRole, page.page_uid)
            self.page_list.addItem(item)
        self.page_list.blockSignals(False)

        if self.pages:
            target = min(max(0, select_row), len(self.pages) - 1)
            self.page_list.setCurrentRow(target)
            self._render_page(target)
        else:
            self.current_page_index = -1
            self.canvas.set_page_content(None, 595.0, 842.0, self.canvas.zoom, [])

    def _on_page_selected(self, row: int) -> None:
        if 0 <= row < len(self.pages):
            self.current_page_index = row
            self._render_page(row)

    def _on_pages_reordered(self) -> None:
        uid_map = {p.page_uid: p for p in self.pages}
        new_order: List[PageRecord] = []
        for i in range(self.page_list.count()):
            uid = self.page_list.item(i).data(Qt.UserRole)
            if uid in uid_map:
                new_order.append(uid_map[uid])
        if len(new_order) == len(self.pages):
            self.pages = new_order
            current_row = self.page_list.currentRow()
            self._refresh_page_list(select_row=max(0, current_row))
            self._mark_dirty()
            self._update_status("Page order updated.")

    def remove_selected_page(self) -> None:
        if not self.pages or self.current_page_index < 0:
            return
        removed = self.pages.pop(self.current_page_index)
        self._refresh_page_list(select_row=self.current_page_index)
        self._mark_dirty()
        self._update_status(f"Removed page: {removed.display_name}")

    def adjust_zoom(self, delta: float) -> None:
        new_zoom = round(min(3.5, max(0.4, self.canvas.zoom + delta)), 2)
        if new_zoom == self.canvas.zoom:
            return
        self.canvas.zoom = new_zoom
        self.zoom_label.setText(f" {int(round(new_zoom * 100))}% ")
        if 0 <= self.current_page_index < len(self.pages):
            self._render_page(self.current_page_index)

    def _render_page(self, index: int) -> None:
        if not (0 <= index < len(self.pages)):
            return
        self.current_page_index = index
        rec = self.pages[index]
        doc = self.open_docs.get(rec.source_id)
        if doc is None:
            return

        pdf_page = doc.load_page(rec.source_page_index)
        rect = pdf_page.rect
        mat = fitz.Matrix(self.canvas.zoom, self.canvas.zoom)
        pix = pdf_page.get_pixmap(matrix=mat, alpha=False)

        img_format = QImage.Format_RGB888
        qimg = QImage(pix.samples, pix.width, pix.height, pix.stride, img_format).copy()
        qpix = QPixmap.fromImage(qimg)

        self.canvas.set_page_content(
            qpix, rect.width, rect.height, self.canvas.zoom, rec.annotations
        )

    def insert_image_dialog(self) -> None:
        if not self.pages or self.current_page_index < 0:
            QMessageBox.information(self, "No Page", "Import a PDF or image page before inserting an image overlay.")
            return
        img_path, _ = QFileDialog.getOpenFileName(
            self, "Insert Image Overlay", "", "Images (*.png *.jpg *.jpeg *.bmp *.webp)"
        )
        if not img_path:
            return

        try:
            with Image.open(img_path) as im:
                im = im.convert("RGBA")
                max_dim = 260
                im.thumbnail((max_dim, max_dim))
                buf = io.BytesIO()
                im.save(buf, format="PNG")
                b64_str = base64.b64encode(buf.getvalue()).decode("ascii")
                w_pt, h_pt = float(im.width), float(im.height)
        except Exception as exc:
            QMessageBox.warning(self, "Image Error", f"Failed to load image:\n{exc}")
            return

        rec = self.pages[self.current_page_index]
        ann = {
            "id": uuid.uuid4().hex,
            "type": "image",
            "x": 60.0,
            "y": 60.0,
            "width": w_pt,
            "height": h_pt,
            "image_b64": b64_str,
        }
        rec.annotations.append(ann)
        self.canvas.selected_id = ann["id"]
        self._set_tool("select")
        self._mark_dirty()
        self.canvas.update()
        self._update_status("Image inserted. Drag to position it on the page.")

    def delete_selected_annotation(self) -> None:
        if self.canvas.delete_selected():
            self._update_status("Selected annotation removed.")
        else:
            self._update_status("No annotation selected.")

    def save_project(self) -> None:
        if not self.pages:
            QMessageBox.information(self, "Empty Workspace", "Import at least one PDF or image before saving.")
            return

        default_path = str(self.current_project_path) if self.current_project_path else "workspace.pdffiq"
        save_path_str, _ = QFileDialog.getSaveFileName(
            self, "Save PDFfiq Project", default_path, "PDFfiq Project (*.pdffiq)"
        )
        if not save_path_str:
            return
        if not save_path_str.lower().endswith(".pdffiq"):
            save_path_str += ".pdffiq"

        save_path = Path(save_path_str)
        used_sources = {p.source_id for p in self.pages}

        manifest = {
            "version": 1,
            "sources": {sid: f"sources/{sid}.pdf" for sid in used_sources},
            "pages": [
                {
                    "page_uid": p.page_uid,
                    "source_id": p.source_id,
                    "source_page_index": p.source_page_index,
                    "display_name": p.display_name,
                    "annotations": p.annotations,
                }
                for p in self.pages
            ],
        }

        try:
            with zipfile.ZipFile(save_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("project.json", json.dumps(manifest, indent=2))
                for sid in used_sources:
                    src_file = self.source_pdfs.get(sid)
                    if src_file and src_file.exists():
                        zf.write(src_file, arcname=f"sources/{sid}.pdf")
        except Exception as exc:
            QMessageBox.critical(self, "Save Error", f"Could not save project:\n{exc}")
            return

        self.current_project_path = save_path
        self.is_dirty = False
        self.setWindowTitle(f"PDFfiq – {save_path.name}")
        self._update_status(f"Saved portable project to {save_path.name}")

    def open_project(self) -> None:
        proj_str, _ = QFileDialog.getOpenFileName(
            self, "Open PDFfiq Project", "", "PDFfiq Project (*.pdffiq)"
        )
        if not proj_str:
            return

        proj_path = Path(proj_str)
        try:
            with zipfile.ZipFile(proj_path, "r") as zf:
                manifest = json.loads(zf.read("project.json").decode("utf-8"))
                self._close_all_docs()
                self.source_pdfs.clear()
                self.pages.clear()
                self.canvas._image_cache.clear()

                for sid, arc_path in manifest.get("sources", {}).items():
                    extracted_pdf = self.temp_dir / f"{sid}.pdf"
                    extracted_pdf.write_bytes(zf.read(arc_path))
                    self.source_pdfs[sid] = extracted_pdf
                    self.open_docs[sid] = fitz.open(str(extracted_pdf))

                for pdata in manifest.get("pages", []):
                    self.pages.append(
                        PageRecord(
                            page_uid=pdata.get("page_uid", uuid.uuid4().hex),
                            source_id=pdata["source_id"],
                            source_page_index=int(pdata["source_page_index"]),
                            display_name=pdata.get("display_name", "Page"),
                            annotations=pdata.get("annotations", []),
                        )
                    )
        except Exception as exc:
            QMessageBox.critical(self, "Open Error", f"Could not open .pdffiq file:\n{exc}")
            return

        self.current_project_path = proj_path
        self.is_dirty = False
        self.setWindowTitle(f"PDFfiq – {proj_path.name}")
        self._refresh_page_list(select_row=0)
        self._update_status(f"Loaded project {proj_path.name} ({len(self.pages)} pages).")

    @staticmethod
    def _hex_to_rgb_float(hex_color: str) -> Tuple[float, float, float]:
        c = QColor(hex_color)
        return (c.redF(), c.greenF(), c.blueF())

    def _build_composited_pdf(self) -> fitz.Document:
        """Builds a single merged PyMuPDF document containing all pages, strokes, text, and images."""
        out_doc = fitz.open()

        for rec in self.pages:
            src_doc = self.open_docs.get(rec.source_id)
            if src_doc is None:
                continue
            out_doc.insert_pdf(
                src_doc,
                from_page=rec.source_page_index,
                to_page=rec.source_page_index,
            )
            page = out_doc[-1]

            for ann in rec.annotations:
                atype = ann.get("type")
                if atype in ("pen", "highlight"):
                    pts = ann.get("points", [])
                    if len(pts) < 2:
                        continue
                    rgb = self._hex_to_rgb_float(ann.get("color", "#E53935"))
                    opacity = float(ann.get("opacity", 1.0))
                    width = float(ann.get("width", 3))
                    shape = page.new_shape()
                    for i in range(len(pts) - 1):
                        p1 = fitz.Point(pts[i][0], pts[i][1])
                        p2 = fitz.Point(pts[i + 1][0], pts[i + 1][1])
                        shape.draw_line(p1, p2)
                    shape.finish(
                        color=rgb,
                        width=width,
                        stroke_opacity=opacity,
                        lineCap=1,
                        lineJoin=1,
                    )
                    shape.commit()

                elif atype == "text":
                    x = float(ann.get("x", 50))
                    y = float(ann.get("y", 50))
                    fsize = float(ann.get("font_size", 16))
                    bold = bool(ann.get("bold", False))
                    italic = bool(ann.get("italic", False))
                    rgb = self._hex_to_rgb_float(ann.get("color", "#111111"))

                    if bold and italic:
                        fontname = "hebi"
                    elif bold:
                        fontname = "hebo"
                    elif italic:
                        fontname = "heit"
                    else:
                        fontname = "helv"

                    for idx, line in enumerate(ann.get("text", "").splitlines()):
                        baseline_y = y + (idx + 1) * fsize * 1.15
                        page.insert_text(
                            fitz.Point(x, baseline_y),
                            line,
                            fontsize=fsize,
                            fontname=fontname,
                            color=rgb,
                        )

                elif atype == "image":
                    b64_data = ann.get("image_b64", "")
                    if not b64_data:
                        continue
                    raw_img = base64.b64decode(b64_data)
                    rect = fitz.Rect(
                        float(ann.get("x", 50)),
                        float(ann.get("y", 50)),
                        float(ann.get("x", 50)) + float(ann.get("width", 150)),
                        float(ann.get("y", 50)) + float(ann.get("height", 150)),
                    )
                    page.insert_image(rect, stream=raw_img)

        return out_doc

    def export_document(self) -> None:
        if not self.pages:
            QMessageBox.information(self, "Nothing to Export", "Import at least one PDF or image first.")
            return

        choice = self.export_combo.currentText()

        if choice == "PDF":
            self._export_pdf()
        elif choice == "DOCX":
            self._export_docx()
        elif choice == "DOC (LibreOffice)":
            self._export_doc_libreoffice()
        elif choice == "PPTX":
            self._export_pptx()
        elif choice in ("PNG", "JPG"):
            self._export_images(choice.lower())

    def _export_pdf(self) -> None:
        out_path, _ = QFileDialog.getSaveFileName(self, "Export PDF", "export.pdf", "PDF File (*.pdf)")
        if not out_path:
            return
        if not out_path.lower().endswith(".pdf"):
            out_path += ".pdf"

        doc = self._build_composited_pdf()
        try:
            doc.save(out_path, garbage=3, deflate=True)
            self._update_status(f"Exported PDF to {Path(out_path).name}")
        except Exception as exc:
            QMessageBox.critical(self, "Export Error", f"PDF export failed:\n{exc}")
        finally:
            doc.close()

    def _export_docx(self, target_path: Optional[str] = None) -> Optional[str]:
        if target_path is None:
            target_path, _ = QFileDialog.getSaveFileName(
                self, "Export DOCX", "export.docx", "Word Document (*.docx)"
            )
            if not target_path:
                return None
            if not target_path.lower().endswith(".docx"):
                target_path += ".docx"

        pdf_doc = self._build_composited_pdf()
        word_doc = DocxDocument()

        try:
            for page_idx in range(len(pdf_doc)):
                page = pdf_doc.load_page(page_idx)
                blocks = page.get_text("dict").get("blocks", [])
                for block in blocks:
                    if block.get("type") != 0:
                        continue
                    for line in block.get("lines", []):
                        para = word_doc.add_paragraph()
                        for span in line.get("spans", []):
                            txt = span.get("text", "")
                            if not txt:
                                continue
                            run = para.add_run(txt)
                            run.font.size = Pt(max(8, min(48, round(span.get("size", 11)))))
                            flags = int(span.get("flags", 0))
                            run.bold = bool(flags & 16)
                            run.italic = bool(flags & 2)

                rec = self.pages[page_idx]
                for ann in rec.annotations:
                    if ann.get("type") == "image" and ann.get("image_b64"):
                        img_stream = io.BytesIO(base64.b64decode(ann["image_b64"]))
                        width_in = max(0.5, min(6.0, float(ann.get("width", 150)) / 72.0))
                        word_doc.add_picture(img_stream, width=Inches(width_in))

                if page_idx < len(pdf_doc) - 1:
                    word_doc.add_page_break()

            word_doc.save(target_path)
            self._update_status(f"Exported DOCX to {Path(target_path).name}")
            return target_path
        except Exception as exc:
            QMessageBox.critical(self, "Export Error", f"DOCX export failed:\n{exc}")
            return None
        finally:
            pdf_doc.close()

    def _export_doc_libreoffice(self) -> None:
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            QMessageBox.warning(
                self,
                "LibreOffice Not Found",
                "Legacy .doc export requires LibreOffice installed and available on your system PATH.\n"
                "Please install LibreOffice or export as .docx instead.",
            )
            return

        out_path, _ = QFileDialog.getSaveFileName(
            self, "Export DOC", "export.doc", "Word 97-2003 Document (*.doc)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".doc"):
            out_path += ".doc"

        temp_docx = str(self.temp_dir / f"{uuid.uuid4().hex}.docx")
        created_docx = self._export_docx(target_path=temp_docx)
        if not created_docx:
            return

        out_dir = str(Path(out_path).parent)
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "doc", created_docx, "--outdir", out_dir],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            generated_doc = Path(out_dir) / f"{Path(created_docx).stem}.doc"
            target_doc = Path(out_path)
            if generated_doc.exists() and generated_doc != target_doc:
                if target_doc.exists():
                    target_doc.unlink()
                generated_doc.rename(target_doc)
            self._update_status(f"Exported DOC via LibreOffice to {target_doc.name}")
        except Exception as exc:
            QMessageBox.critical(self, "LibreOffice Conversion Error", f"Failed to convert to .doc:\n{exc}")

    def _export_pptx(self) -> None:
        out_path, _ = QFileDialog.getSaveFileName(
            self, "Export PPTX", "export.pptx", "PowerPoint Presentation (*.pptx)"
        )
        if not out_path:
            return
        if not out_path.lower().endswith(".pptx"):
            out_path += ".pptx"

        pdf_doc = self._build_composited_pdf()
        prs = Presentation()
        blank_layout = prs.slide_layouts[6]

        try:
            for page_idx in range(len(pdf_doc)):
                page = pdf_doc.load_page(page_idx)
                pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
                img_bytes = pix.tobytes("png")

                slide = prs.slides.add_slide(blank_layout)
                slide_w = prs.slide_width
                slide_h = prs.slide_height

                page_ratio = pix.width / max(1, pix.height)
                slide_ratio = slide_w / max(1, slide_h)

                if page_ratio > slide_ratio:
                    w = slide_w
                    h = int(slide_w / page_ratio)
                    left = 0
                    top = int((slide_h - h) / 2)
                else:
                    h = slide_h
                    w = int(slide_h * page_ratio)
                    top = 0
                    left = int((slide_w - w) / 2)

                slide.shapes.add_picture(io.BytesIO(img_bytes), left, top, width=w, height=h)

            prs.save(out_path)
            self._update_status(f"Exported PPTX to {Path(out_path).name}")
        except Exception as exc:
            QMessageBox.critical(self, "Export Error", f"PPTX export failed:\n{exc}")
        finally:
            pdf_doc.close()

    def _export_images(self, ext: str) -> None:
        out_dir = QFileDialog.getExistingDirectory(
            self, f"Select Folder for {ext.upper()} Page Exports"
        )
        if not out_dir:
            return

        pdf_doc = self._build_composited_pdf()
        try:
            for page_idx in range(len(pdf_doc)):
                page = pdf_doc.load_page(page_idx)
                pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
                pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                file_path = Path(out_dir) / f"page_{page_idx + 1:03d}.{ext}"
                fmt = "JPEG" if ext == "jpg" else "PNG"
                pil_img.save(str(file_path), format=fmt, quality=95)
            self._update_status(f"Exported {len(pdf_doc)} {ext.upper()} image(s) to {out_dir}")
        except Exception as exc:
            QMessageBox.critical(self, "Export Error", f"Image export failed:\n{exc}")
        finally:
            pdf_doc.close()
