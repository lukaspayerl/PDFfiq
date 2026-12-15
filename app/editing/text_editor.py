class TextEditor:

    DEFAULT_STYLE = {
        "font": "Arial",
        "size": 12,
        "bold": False,
        "italic": False,
        "underline": False,
        "color": "#000000",
        "alignment": "left"
    }

    @staticmethod
    def create_text_style(
        font="Arial",
        size=12,
        bold=False,
        italic=False,
        underline=False,
        color="#000000",
        alignment="left"
    ):
        return {
            "font": font,
            "size": size,
            "bold": bold,
            "italic": italic,
            "underline": underline,
            "color": color,
            "alignment": alignment
        }

    @staticmethod
    def validate_style(style):
        result = TextEditor.DEFAULT_STYLE.copy()
        result.update(style)

        result["size"] = max(1, min(200, int(result["size"])))

        if result["alignment"] not in (
            "left", "center", "right", "justify"
        ):
            result["alignment"] = "left"

        return result
