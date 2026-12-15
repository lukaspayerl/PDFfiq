import fitz
from pathlib import Path


class PDFWriter:

    @staticmethod
    def save_document(document, output_path):
        output_path = Path(output_path)

        if output_path.suffix.lower() != ".pdf":
            output_path = output_path.with_suffix(".pdf")

        document.save(str(output_path), garbage=4, deflate=True)

        return str(output_path)

    @staticmethod
    def add_text(path, page_number, text, x, y,
                 font_size=12, color=(0, 0, 0)):
        with fitz.open(path) as doc:
            page = doc[page_number]

            page.insert_text(
                (x, y),
                text,
                fontsize=font_size,
                color=color
            )

            return doc

    @staticmethod
    def add_image(path, page_number, image_path, rect):
        with fitz.open(path) as doc:
            page = doc[page_number]
            page.insert_image(rect, filename=image_path)
            return doc
