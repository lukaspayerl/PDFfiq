import fitz
from pathlib import Path


class PDFReader:

    @staticmethod
    def open_pdf(path):
        path = Path(path)

        if not path.exists():
            raise FileNotFoundError(path)

        if path.suffix.lower() != ".pdf":
            raise ValueError("The selected file is not a PDF.")

        return fitz.open(str(path))

    @staticmethod
    def get_page_count(path):
        with PDFReader.open_pdf(path) as doc:
            return len(doc)

    @staticmethod
    def extract_text(path, page_number):
        with PDFReader.open_pdf(path) as doc:
            return doc[page_number].get_text("text")

    @staticmethod
    def get_metadata(path):
        with PDFReader.open_pdf(path) as doc:
            return doc.metadata

    @staticmethod
    def get_page_sizes(path):
        with PDFReader.open_pdf(path) as doc:
            return [
                (page.rect.width, page.rect.height)
                for page in doc
            ]
