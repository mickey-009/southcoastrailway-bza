# Certificate Generator (Next.js)

Upload an Excel sheet, upload a certificate template, place the fields, and download
every certificate as one ZIP file (or one file at a time).

## Run it

```bash
npm install
npm run dev        # http://localhost:3000
npm run build && npm start   # production build
```

Requires Node.js 18.17+.

## How it works

1. **Excel** – the first sheet is read in the browser (SheetJS). Column headers are matched
   to the five fields, ignoring case, spaces and `{{ }}`:

   | Placeholder            | Accepted headers (examples)                       |
   |------------------------|---------------------------------------------------|
   | `{{certificate No}}`   | `certificate No`, `Certificate_No`, `certno`      |
   | `{{UID no}}`           | `UID no`, `uid`, `UID_NO`                         |
   | `{{Name}}`             | `Name`, `Student Name`, `Candidate Name`          |
   | `{{father Name}}`      | `father Name`, `Father's Name`, `Guardian Name`   |
   | `{{Photo}}`            | `Photo`, `Image`, `Picture`                       |

   Fields whose column is missing are greyed out and not drawn.

2. **Template** – upload it each time: a Word (.docx) file with placeholders, or a PDF, PNG, JPG or WebP. For a PDF, only the first page is used. Orientation (portrait / landscape) is
   detected from the image size, the PDF / Word / PowerPoint pages follow it, and the best layout
   for that orientation is applied automatically (photo left + text on the right for landscape;
   photo top-centre + name below for portrait). You can still fine-tune the fields.

3. **Photos** – put each student's photo inside the Excel file, in the Photo column
   (Insert → Picture, or Excel 365 "Place in cell"). The app reads the images from the file and
   matches each one to its row. No separate photo upload is needed.

4. **Field placement** – check the layout, then drag fields or adjust size, font, colour, bold,
   alignment, max width and photo size in the settings panel. "Reset to best layout" restores the
   preset. Positions are stored as percentages, so they work at any template resolution.

5. **Output** – for each row, the certificate is rendered in the browser (HTML canvas) and
   encoded in every selected format:

   | Option | File                                        |
   |--------|---------------------------------------------|
   | JPEG   | `.jpeg`                                     |
   | JPG    | `.jpg` (same encoding as JPEG)              |
   | PNG    | `.png`                                      |
   | WebP   | `.webp` (needs a browser that can encode WebP, e.g. Chrome, Edge, Firefox) |
   | PDF    | `.pdf` (one page per certificate)           |
   | DOC    | `.docx` (Word; one document per certificate) |
   | PPT    | `.pptx` (PowerPoint; one slide per certificate) |

   **Download all** packs every certificate × every selected format into one ZIP.
   **Individual download** buttons let you save a single certificate in any format.

## Word (.docx) templates

Upload a Word file that contains placeholders such as `{{certificate No}}`, `{{UID no}}`,
`{{Name}}`, `{{father Name}}` and `{{Photo}}`. Each placeholder is filled from the sheet column with
the matching name (spacing and capital letters don't matter). `{{Photo}}` is replaced with the row's photo,
3.5 cm wide with its proportions kept, or left blank if the row has none.

- The Word design is used as it is, so portrait or landscape comes from the document itself.
- The fields are placed in Word, so the field editor is not shown for Word templates.
- **DOC** outputs are the filled `.docx` files. **PDF**, **PNG**, **JPEG**, **WebP** and **PPT** outputs
  are made by converting the filled Word file with **LibreOffice**, which must be installed on the
  computer that runs the app (free from libreoffice.org). If it is installed somewhere other than the
  default `soffice` command, set `SOFFICE_PATH` to its full path.
- For high-resolution PNG output (300 dpi), install Poppler (`pdftoppm`). If it is missing, PNG output is
  made by LibreOffice at screen resolution instead. Set `PDFTOPPM_PATH` if it is not on the PATH.
- Word templates are converted on the server, through `/api/generate`. Image and PDF templates are still
  drawn in the browser. So Word templates need `npm run dev` or `npm start`, not a static host.

## Notes and limits

- Photos must be inside the workbook. Images placed in a cell with a formula or a
  linked picture (a link to a file on disk) are not included.
- `DOC` and `PPT` produce the modern `.docx` and `.pptx` formats. The legacy binary
  `.doc` / `.ppt` formats cannot be written reliably from the browser.
- For image or PDF templates, only the first page of a PDF is used.
- All processing happens in the browser; nothing is uploaded to a server.
- Very large batches (thousands of rows × many formats) use a lot of memory. Generate in
  smaller batches if the browser slows down.

## Project structure

```
app/
  layout.js          root layout
  page.js            home page
  globals.css        styles
public/pdf.worker.min.mjs  PDF reader worker (copied on npm install)
scripts/copy-pdf-worker.mjs copies the worker into public/
components/
  CertificateStudio.js   the 4-step flow (upload → template → place fields → download)
  FieldEditor.js         drag-and-drop field placement
lib/
  fields.js          field definitions, Excel column matching, best-layout presets
  excel.js           reads the spreadsheet and attaches each row's photo
  xlsxImages.js      extracts pictures embedded in the .xlsx file
  imaging.js         image loading and cover-fit drawing
  render.js          draws one certificate onto a canvas
  exporters.js       PNG / JPEG / JPG / WebP / PDF / DOCX / PPTX encoders
  pdfTemplate.js     renders a PDF template's first page to an image
  docxTemplate.js    reads the placeholders from a Word template
app/api/generate/route.js  server endpoint that fills Word templates and makes the files
lib/server/fillDocx.js     fills {{placeholders}} and inserts the photo in a .docx
lib/server/generateDocx.js converts with LibreOffice and builds each format
  download.js        save-file helpers
```
