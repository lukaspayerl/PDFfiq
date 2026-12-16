# PDFfiq

PDFfiq is a Windows application for working with PDF documents and images.

It allows you to import, combine, organize, edit and export documents. All processing happens locally on your computer.

## Download

### [Download PDFfiq for Windows](https://github.com/lukaspayerl/PDFfiq/releases/latest/download/PDFfiq-Windows.zip)

Extract the ZIP file and run PDFfiq.exe.

[All releases](https://github.com/lukaspayerl/PDFfiq/releases)

## Features

### Clean Categorized Toolbar
All tools are organized into compact dropdown menus (`File ▾`, `Page ▾`, `Select / Move`, `Writing ▾`, `Draw & Images ▾`, `View ▾`, `Export ▾`) so every control remains accessible on any screen size.

### PDF & Image Management (`File ▾` & `Page ▾`)
- **Import & Combine:** Import multiple PDF documents and images (`PNG`, `JPG`, `JPEG`, `BMP`, `WebP`, `TIFF`) and combine them into a single workspace.
- **Image-to-PDF Conversion:** Automatically convert imported images into PDF pages.
- **Rotate Pages:** Rotate individual pages in **90° steps** (`+90°`, `-90°`, `180°`, up to a full `360°` cycle), preserved in previews and exports.
- **Remove & Reorder:** Delete selected pages using **Remove Page** or rearrange page order via drag and drop in the sidebar.
- **Zoom Controls (`View ▾`):** Zoom in (`+20%`), zoom out (`-20%`), or reset to `100%`.

### Writing & Existing PDF Text Editing (`Writing ▾`)
- **Insert New Text Boxes:** Click anywhere on a page to place formatted text boxes, and double-click to edit them anytime.
- **Edit Existing PDF Text:** Click directly on existing text inside an imported PDF to modify or replace it in place.
- **Typography & Styling:** Customize font family, text size, **Bold**, **Italic**, and text color.
- **Move Freely:** Drag placed or edited text boxes anywhere on the page in **Select / Move** mode.

### Drawing & Image Editing (`Draw & Images ▾`)
- **Freehand Pen & Transparent Highlighter:** Draw freehand strokes or semi-transparent highlights with adjustable line thickness and colors.
- **Insert Image Overlays:** Place `PNG`, `JPG`, `JPEG`, `BMP`, or `WebP` images onto pages and drag them into position.
- **Edit Existing PDF Images:** Click directly on embedded images inside an imported PDF to replace them with a new image file or remove them.
- **Delete Selection:** Remove any selected stroke, text box, or image via the menu or the `Delete` / `Backspace` key.

### Project Management (`File ▾`)
- Save editable PDFfiq workspaces as portable `.pdffiq` files.
- Reopen saved projects reliably even if the original source PDFs or images were moved or deleted.
- Keep source documents, page rotations, page order, text edits, images, and annotations together in one self-contained file.

### Multi-Format Export (`Export ▾`)
- **PDF (`.pdf`):** Merged document with all rotations, text edits, drawings, transparent highlights, and images preserved.
- **Word (`.docx`):** Text extraction with basic font sizing, bold/italic styling, and embedded images.
- **PowerPoint (`.pptx`):** Presentation slides rendered from composited PDF pages.
- **Images (`.png` / `.jpg`):** High-resolution individual page image exports.
- **Legacy Word (`.doc`):** Conversion through a local LibreOffice installation (`soffice`).

## Privacy

All documents are processed locally. No cloud storage or uploads are used.

## Technology

- Python 3.12
- PySide6
- PyMuPDF
- python-docx
- python-pptx
- Pillow
- PyInstaller
