import fitz
from docx import Document
from docx.shared import Inches, Pt


class PDFToDOCX:

    @staticmethod
    def convert(pdf_path, output_path):
        word = Document()

        with fitz.open(pdf_path) as pdf:
            for index, page in enumerate(pdf):
                if index > 0:
                    word.add_page_break()

                blocks = page.get_text("dict")["blocks"]

                for block in blocks:
                    if block.get("type") != 0:
                        continue

                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            text = span.get("text", "")

                            if not text.strip():
                                continue

                            paragraph = word.add_paragraph()
                            run = paragraph.add_run(text)

                            run.font.size = Pt(
                                max(6, min(72, span.get("size", 11)))
                            )

                            font_name = span.get("font", "Arial")
                            run.font.name = font_name[:31]

                            flags = span.get("flags", 0)
                            run.bold = bool(flags & 16)
                            run.italic = bool(flags & 2)

        word.save(output_path)
        return output_path
