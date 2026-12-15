import fitz
from pathlib import Path


class PDFMerger:

    @staticmethod
    def merge_files(paths, output_path):
        result = fitz.open()

        try:
            for path in paths:
                with fitz.open(path) as source:
                    result.insert_pdf(source)

            result.save(output_path, garbage=4, deflate=True)

        finally:
            result.close()

        return output_path

    @staticmethod
    def merge_selected_pages(pages, output_path):
        """
        pages: list of (pdf_path, page_number)
        """
        result = fitz.open()

        try:
            for path, page_number in pages:
                with fitz.open(path) as source:
                    if not 0 <= page_number < len(source):
                        raise IndexError("Invalid PDF page number.")

                    result.insert_pdf(
                        source,
                        from_page=page_number,
                        to_page=page_number
                    )

            result.save(output_path, garbage=4, deflate=True)

        finally:
            result.close()

        return output_path
