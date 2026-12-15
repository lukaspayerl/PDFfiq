# PDFfiq

### One workspace. Every document. Total control.

PDFfiq is a free, minimalistic, and open-source desktop document workspace for Windows.

Import, combine, organize, annotate, and export PDF documents in one modern application—100% locally without subscriptions or cloud storage.

## Download PDFfiq

### [Download PDFfiq for Windows](https://github.com/lukaspayerl/PDFfiq/releases/latest/download/PDFfiq-Windows.zip)

Download the latest stable version, extract the ZIP archive, and launch `PDFfiq.exe`.

[View all releases](https://github.com/lukaspayerl/PDFfiq/releases)

## Features

### PDF management
- Import multiple PDF documents.
- Combine PDF pages into one document.
- Remove selected pages using the **✂ Remove Page** tool.
- Rearrange pages using drag and drop in the sidebar.
- Preview and zoom into PDF pages (`Zoom -` / `Zoom +`).

### Text editing and annotations
- Insert text boxes anywhere on a page and double-click to edit existing text boxes.
- Move inserted text boxes in **Select / Move** mode.
- Change font family and font size.
- Bold and italic formatting.
- Choose text and drawing colors.

### Drawing tools
- Freehand pen.
- Transparent highlighter.
- Adjustable line thickness.
- Delete selected annotations using **Delete Selection** or the `Delete` / `Backspace` key.

### Image tools
- Insert images (PNG, JPG, JPEG, BMP, WebP) into PDF pages.
- Move inserted images freely on the page.
- Preserve inserted images in PDF and DOCX exports.

### Project management
- Save editable PDFfiq workspaces as portable `.pdffiq` files.
- Reopen saved projects even if the original PDFs were moved or deleted.
- Keep source PDFs, page order, text boxes, images, and annotations together in one self-contained project file.

### Export
- **PDF:** Merged document with all drawings, transparent highlights, text boxes, and images preserved.
- **DOCX:** Text extraction with basic font sizing, bold/italic styling, and embedded images.
- **PPTX:** Presentation slides rendered from composited PDF pages.
- **PNG and JPG:** High-resolution individual page image exports.
- **DOC:** Conversion through a local LibreOffice installation (`soffice`).

> **Display tip:** Maximize the PDFfiq window to view all toolbar controls. On smaller screens or high Windows display scaling, if the **Export** button extends past the right edge, choose your format in the top-right dropdown, press `Tab` once, and press `Enter`.

## Privacy

PDFfiq is designed to process all documents locally on your computer.

Your PDF documents and `.pdffiq` projects are never uploaded to an external cloud service.

## Technology

- Python 3.12
- PySide6
- PyMuPDF
- python-docx
- python-pptx
- Pillow
- PyInstaller

## Development status

PDFfiq is under active development.

Some advanced features are not yet available, including direct in-place editing of pre-existing native PDF text, interactive image resize handles, full multi-step undo/redo, and complete Word-style layout reconstruction.

## Contributing

PDFfiq welcomes contributions, bug reports, and feature suggestions.

Feel free to fork the project and submit pull requests.

## License

PDFfiq is free and open-source software licensed under the
GNU Affero General Public License v3.0 or later
(AGPL-3.0-or-later).

See the [LICENSE](LICENSE) file for the complete license terms.

Third-party dependencies (such as PyMuPDF and PySide6) remain subject to their respective licenses.
