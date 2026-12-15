import fitz


class ImageEditor:

    @staticmethod
    def insert_image(path, page_number, image_path, rect):
        with fitz.open(path) as doc:
            page = doc[page_number]

            page.insert_image(
                fitz.Rect(*rect),
                filename=image_path
            )

            return True

    @staticmethod
    def extract_images(path, page_number, output_folder):
        import os

        os.makedirs(output_folder, exist_ok=True)
        extracted = []

        with fitz.open(path) as doc:
            page = doc[page_number]

            for index, image in enumerate(page.get_images(full=True)):
                xref = image[0]
                data = doc.extract_image(xref)

                filename = os.path.join(
                    output_folder,
                    f"image_{page_number + 1}_{index + 1}."
                    f"{data['ext']}"
                )

                with open(filename, "wb") as file:
                    file.write(data["image"])

                extracted.append(filename)

        return extracted

    @staticmethod
    def get_image_positions(path, page_number):
        with fitz.open(path) as doc:
            page = doc[page_number]
            positions = []

            for image in page.get_images(full=True):
                xref = image[0]

                for rect in page.get_image_rects(xref):
                    positions.append({
                        "xref": xref,
                        "rect": [
                            rect.x0, rect.y0,
                            rect.x1, rect.y1
                        ]
                    })

            return positions
