class ScissorsTool:

    @staticmethod
    def remove_pages(page_list, selected_rows):
        """
        Removes selected rows from a working page list.
        Original PDF files remain unchanged.
        """
        for row in sorted(set(selected_rows), reverse=True):
            if 0 <= row < len(page_list):
                page_list.pop(row)

        return page_list

    @staticmethod
    def extract_pages(page_list, selected_rows):
        return [
            page_list[row]
            for row in sorted(set(selected_rows))
            if 0 <= row < len(page_list)
        ]
