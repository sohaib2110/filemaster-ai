# sohaib

Document conversion that runs entirely in the browser. Files are never uploaded to a server.

## What it does (real, tested)

| Conversion | Status |
|---|---|
| PDF → Excel (Arabic/English tables) | works, 100% cell match on the test invoice |
| PDF → Word | works, text + bold/italic/size, pages kept |
| Word → PDF | works, image-based PDF (correct Arabic shaping) |
| Excel → PDF | works, numbers keep their decimals and leading zeros |
| PDF → PowerPoint | works, one slide per page as an image |
| PowerPoint → PDF | works, slides rebuilt from text + images |
| JPG/PNG → PDF | works |
| PDF → PNG/JPG | works, 150/200/300 DPI, zipped |
| Images → editable text (OCR) | works, Arabic + English (Tesseract.js) |
| Scanned PDF → Excel | works via OCR |
| Editable table before download | works (every cell editable) |

## Honest limits

- 25 MB per file (browser memory), 5 files per batch.
- Word/Excel/PowerPoint → PDF produce **image-based** PDFs: the look and Arabic are right, the text is not selectable. Use Print → Save as PDF for a selectable version.
- PDF → Word rebuilds text, not the exact layout.
- Arabic text extracted from PDFs printed by Chrome/Safari can come out with scrambled word order.
- OCR accuracy depends on scan quality.

## Stack

Static site, no build step, no server: PDF.js, SheetJS, docx, mammoth, PptxGenJS, Tesseract.js, pdf-lib, jsPDF, html2canvas, JSZip — all vendored locally.

## Run locally

    python3 -m http.server 8000

## Tests

- `tests/run.mjs` — accuracy harness (Node): builds the real outputs from Arabic/English fixtures and measures cell accuracy, number preservation, text similarity, OCR recall. Results land in `tests/results.json`.
- `e2e.mjs` — drives the real page in headless Chrome, uploads files, runs every conversion, checks the produced blobs.

## Ownership

Code and content belong to Suhaib Ibrahim. No paid services are used.

## Offline (PWA)

After the first visit the whole app (all libraries, Arabic + English OCR data) is cached by a service worker. Later it opens and converts with no internet. Install it from the browser menu ("Install app" / "Add to Home screen").
