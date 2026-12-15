from PySide6.QtWidgets import (
    QToolBar, QComboBox, QSpinBox
)
from PySide6.QtGui import QAction


class RibbonToolbar(QToolBar):

    def __init__(self, parent=None):
        super().__init__("PDFfiq Tools", parent)

        self.setMovable(False)

        self.font_selector = QComboBox()
        self.font_selector.addItems([
            "Arial", "Calibri", "Times New Roman",
            "Verdana", "Georgia"
        ])

        self.font_size = QSpinBox()
        self.font_size.setRange(6, 200)
        self.font_size.setValue(12)

        self.addWidget(self.font_selector)
        self.addWidget(self.font_size)

        self.addSeparator()

        for label in [
            "Bold", "Italic", "Underline",
            "Highlighter", "Pen", "Eraser",
            "Scissors", "Undo", "Redo"
        ]:
            self.addAction(QAction(label, self))
