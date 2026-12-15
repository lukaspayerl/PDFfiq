import fitz


class DrawingTools:

    @staticmethod
    def add_highlight(path, page_number, start, end):
        with fitz.open(path) as doc:
            page = doc[page_number]

            areas = page.search_for(
                "",
                quads=True
            )

            if not areas:
                return False

            return True

    @staticmethod
    def add_freehand(path, page_number, points,
                     color=(1, 0, 0), width=2):
        with fitz.open(path) as doc:
            page = doc[page_number]

            if len(points) < 2:
                return False

            shape = page.new_shape()
            shape.draw_polyline(points)

            shape.finish(
                color=color,
                width=width,
                closePath=False
            )

            shape.commit()
            return True

    @staticmethod
    def add_highlight_rect(path, page_number, rect,
                           color=(1, 1, 0)):
        with fitz.open(path) as doc:
            page = doc[page_number]

            annotation = page.add_rect_annot(rect)
            annotation.set_colors(stroke=color, fill=color)
            annotation.set_opacity(0.3)
            annotation.update()

            return True
