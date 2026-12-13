PDFmyLOVE by rance
==================
PDF to Word converter. Plain HTML, CSS and JavaScript.

HOW TO RUN
  Double-click index.html to open it in any browser.
  No installation and no internet needed.

## Features

### Converter
- Select a PDF using the file explorer, or drag and drop it onto the page
- Preview the first page and file name before converting
- Converts the PDF to an editable Word file (`.docx`)
- Keeps text formatting, pictures and bordered tables as closely as possible
- Shows page-by-page progress while converting
- Downloads the Word file automatically after conversion
- Files stay on your computer and are never uploaded to a server

### File controls
- **View (eye icon):** popup preview of all pages with scrolling. Close it with the X button, the Esc key or a click outside
- **Remove (X icon):** removes the uploaded file and returns to the first page
- **Add (+ button):** replaces the current file with another PDF
- **Back arrow:** convert another file
- **Trash icon:** clears the stored files
- Error messages for non-PDF, unreadable and password-protected files

### SIMPLE PAGES
  index.html     1. Select or drop a PDF
  preview.html   2. Preview and convert
  download.html  3. Download (starts automatically)

### Built With
- HTML5
- CSS3
- JavaScript
- [PDF.js](https://mozilla.github.io/pdf.js/) 3.11.174 (reads the PDF)
- [JSZip](https://stuk.github.io/jszip/) 3.10.1 (creates the `.docx` file)
- IndexedDB (passes the file between pages)
- [Figtree](https://fonts.google.com/specimen/Figtree) font

## Project Structure
```
PDFmyLOVE/
├── index.html
├── preview.html
├── download.html
├── favicon.svg
├── README.txt
├── css/
│   └── style.css        # design and colors
├── js/
│   ├── store.js         # saves the file between pages
│   ├── home.js          # page 1
│   ├── preview.js       # page 2
│   ├── viewer.js        # popup PDF preview
│   ├── download.js      # page 3
│   └── converter.js     # PDF to Word conversion
├── lib/
│   ├── pdf.min.js
│   ├── pdf.worker.min.js
│   └── jszip.min.js
└── fonts/               # Figtree font files and license
```

## LIMITS
  - Scanned PDFs become pictures in Word; the text is not editable (no OCR).
  - Tables are detected from their border lines. Borderless tables become tabbed text.
  - Complex layouts (columns, rotated text, charts drawn as shapes) may shift or be lost.
  - Password-protected PDFs are not supported.


## Author

**Rance Rocreo**

- [Portfolio](https://ron25.my.canva.site/rancerocreo)
- [GitHub](https://github.com/Rxncx)
- [Facebook](https://www.facebook.com/rancerocreo/)
- [TikTok](https://www.tiktok.com/@rancerocreo)
- [LinkedIn](https://www.linkedin.com/in/rance-rocreo)

