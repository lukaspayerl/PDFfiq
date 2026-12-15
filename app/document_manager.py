from pathlib import Path
import fitz


class DocumentManager:

    def __init__(self):
        self.documents = []
        self.pages = []

    def add_document(self, path):
        path = str(Path(path).resolve())

        if not Path(path).is_file():
            raise FileNotFoundError(path)

        with fitz.open(path) as doc:
            if not doc.is_pdf:
                raise ValueError("Invalid PDF.")
            page_count = len(doc)

        self.documents.append(path)

        for number in range(page_count):
            self.pages.append((path, number))

        return page_count

    def remove_pages(self, indices):
        for index in sorted(set(indices), reverse=True):
            if 0 <= index < len(self.pages):
                self.pages.pop(index)

    def reorder_pages(self, new_order):
        if sorted(new_order) != list(range(len(self.pages))):
            raise ValueError("Invalid page order.")

        self.pages = [
            self.pages[index] for index in new_order
        ]

    def get_pages(self):
        return list(self.pages)

    def clear(self):
        self.documents.clear()
        self.pages.clear()
