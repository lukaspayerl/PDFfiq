import fitz
from PySide6.QtGui import QImage, QPixmap


class PDFRenderer:

    @staticmethod
    def render_page(path, page_number, zoom=1.5):
        with fitz.open(path) as doc:
            page = doc.load_page(page_number)

            pix = page.get_pixmap(
                matrix=fitz.Matrix(zoom, zoom),
                alpha=False
            )

            image = QImage(
                pix.samples,
                pix.width,
                pix.height,
                pix.stride,
                QImage.Format.Format_RGB888
            ).copy()

            return QPixmap.fromImage(image)
