import fitz
import io

from pptx import Presentation
from pptx.util import Inches


class PDFToPPTX:

    @staticmethod
    def convert(pdf_path, output_path):
        presentation = Presentation()

        presentation.slide_width = Inches(13.333)
        presentation.slide_height = Inches(7.5)

        blank_layout = presentation.slide_layouts[6]

        with fitz.open(pdf_path) as pdf:
            for page in pdf:
                slide = presentation.slides.add_slide(blank_layout)

                pix = page.get_pixmap(
                    matrix=fitz.Matrix(2, 2),
                    alpha=False
                )

                image = io.BytesIO(pix.tobytes("png"))

                slide.shapes.add_picture(
                    image,
                    0, 0,
                    width=presentation.slide_width,
                    height=presentation.slide_height
                )

        presentation.save(output_path)
        return output_path
