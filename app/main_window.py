import fitz
import os

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QPixmap, QImage
from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QListWidget, QListWidgetItem, QLabel, QFileDialog,
    QMessageBox, QSplitter, QScrollArea, QToolBar
)


class MainWindow(QMainWindow):

    def __init__(self):
        super().__init__()

        self.setWindowTitle("PDF Studio")
        self.resize(1350, 850)

        self.pages = []
        self.zoom = 1.3

        self.setup_ui()
        self.setStyleSheet("""
            QMainWindow { background: #F4F6FA; }
            QWidget {
                font-family: Segoe UI;
                color: #263248;
                font-size: 10pt;
            }
            QToolBar {
                background: white;
                border: none;
                padding: 12px;
                spacing: 10px;
            }
            QToolButton {
                background: #EEF2F8;
                border-radius: 6px;
                padding: 9px;
            }
            QListWidget, QScrollArea {
                background: white;
                border: 1px solid #E1E6EF;
                border-radius: 9px;
            }
            QListWidget::item:selected {
                background: #DCE9FF;
                color: #174B94;
            }
        """)

    def setup_ui(self):
        toolbar = QToolBar()
        toolbar.setMovable(False)
        self.addToolBar(toolbar)

        actions = [
            ("＋ Add PDFs", self.add_pdfs),
            ("✂ Remove pages", self.remove_pages),
            ("＋ Zoom", lambda: self.change_zoom(0.2)),
            ("－ Zoom", lambda: self.change_zoom(-0.2)),
            ("↓ Export PDF", self.export_pdf)
        ]

        for label, callback in actions:
            action = QAction(label, self)
            action.triggered.connect(callback)
            toolbar.addAction(action)

        root = QWidget()
        layout = QHBoxLayout(root)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        left = QWidget()
        left_layout = QVBoxLayout(left)

        left_layout.addWidget(QLabel("DOCUMENT PAGES"))

        self.page_list = QListWidget()
        self.page_list.setSelectionMode(
            QListWidget.SelectionMode.ExtendedSelection
        )
        self.page_list.setDragDropMode(
            QListWidget.DragDropMode.InternalMove
        )
        self.page_list.currentItemChanged.connect(self.show_page)
        self.page_list.model().rowsMoved.connect(
            self.update_page_order
        )

        left_layout.addWidget(self.page_list)

        right = QWidget()
        right_layout = QVBoxLayout(right)

        right_layout.addWidget(QLabel("DOCUMENT PREVIEW"))

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.preview = QLabel("Import a PDF to get started")
        self.preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll.setWidget(self.preview)

        right_layout.addWidget(self.scroll)

        splitter.addWidget(left)
        splitter.addWidget(right)
        splitter.setSizes([350, 1000])

        layout.addWidget(splitter)
        self.setCentralWidget(root)

        self.statusBar().showMessage("Ready")

    def add_pdfs(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "Add PDFs", "", "PDF files (*.pdf)"
        )

        for path in files:
            try:
                with fitz.open(path) as doc:
                    for number in range(len(doc)):
                        self.pages.append((path, number))

                        name = os.path.basename(path)
                        item = QListWidgetItem(
                            f"{name} — Page {number + 1}"
                        )
                        item.setData(
                            Qt.ItemDataRole.UserRole,
                            (path, number)
                        )
                        self.page_list.addItem(item)

            except Exception as error:
                QMessageBox.warning(self, "Import error", str(error))

        if self.page_list.count():
            self.page_list.setCurrentRow(0)

        self.statusBar().showMessage(
            f"{self.page_list.count()} pages loaded"
        )

    def show_page(self, current, previous=None):
        if current is None:
            return

        path, number = current.data(Qt.ItemDataRole.UserRole)

        try:
            with fitz.open(path) as doc:
                page = doc[number]
                pix = page.get_pixmap(
                    matrix=fitz.Matrix(self.zoom, self.zoom),
                    alpha=False
                )

                image = QImage(
                    pix.samples,
                    pix.width,
                    pix.height,
                    pix.stride,
                    QImage.Format.Format_RGB888
                ).copy()

                self.preview.setPixmap(QPixmap.fromImage(image))

        except Exception as error:
            QMessageBox.warning(self, "Preview error", str(error))

    def remove_pages(self):
        selected = self.page_list.selectedItems()

        if not selected:
            QMessageBox.information(
                self, "Scissors", "Select pages to remove."
            )
            return

        answer = QMessageBox.question(
            self,
            "Remove pages",
            f"Remove {len(selected)} selected pages?"
        )

        if answer == QMessageBox.StandardButton.Yes:
            for item in selected:
                self.page_list.takeItem(self.page_list.row(item))

    def update_page_order(self, *args):
        self.statusBar().showMessage("Page order updated")

    def change_zoom(self, amount):
        self.zoom = max(0.4, min(4.0, self.zoom + amount))

        item = self.page_list.currentItem()
        if item:
            self.show_page(item)

    def export_pdf(self):
        if self.page_list.count() == 0:
            QMessageBox.information(
                self, "Export", "No pages to export."
            )
            return

        path, _ = QFileDialog.getSaveFileName(
            self, "Export PDF", "Combined.pdf",
            "PDF Files (*.pdf)"
        )

        if not path:
            return

        if not path.lower().endswith(".pdf"):
            path += ".pdf"

        output = fitz.open()

        try:
            for index in range(self.page_list.count()):
                item = self.page_list.item(index)
                source_path, number = item.data(
                    Qt.ItemDataRole.UserRole
                )

                with fitz.open(source_path) as source:
                    output.insert_pdf(
                        source,
                        from_page=number,
                        to_page=number
                    )

            output.save(path)
            QMessageBox.information(
                self, "Success", "PDF exported successfully!"
            )

        except Exception as error:
            QMessageBox.critical(self, "Export error", str(error))

        finally:
            output.close()
