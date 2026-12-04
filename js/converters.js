// Real converters. Every function returns {blob, filename, notes[]} or throws.
import { extractPages, buildGrid, pageToCanvas, openPdf } from './pdftext.js';
import { htmlToPdfBlob, canvasToBlob, baseName, isArabicText, escapeHtml, arabicRatio } from './util.js';

export const TARGETS = {
  pdf: [
    ['xlsx', 'PDF → Excel'],
    ['docx', 'PDF → Word'],
    ['pptx', 'PDF → PowerPoint'],
    ['png', 'PDF → PNG'],
    ['jpg', 'PDF → JPG'],
    ['ocr-txt', 'PDF → نص (OCR)'],
    ['ocr-docx', 'PDF → Word (OCR)']
  ],
  docx: [['pdf', 'Word → PDF'], ['txt', 'Word → نص']],
  xlsx: [['pdf', 'Excel → PDF'], ['csv', 'Excel → CSV']],
  pptx: [['pdf', 'PowerPoint → PDF']],
  image: [['pdf', 'صورة → PDF'], ['ocr-txt', 'صورة → نص (OCR)'], ['ocr-docx', 'صورة → Word (OCR)']]
};

export function targetsFor(kind) { return TARGETS[kind] || []; }

/* ---------------- PDF -> Excel ---------------- */
function gridFromBoxes(boxes) {
  const lines = [];
  for (const b of boxes.slice().sort((a, c) => a.y - c.y || a.x - c.x)) {
    const tol = Math.max(4, (b.h || 10) * 0.6);
    let line = lines.find(l => Math.abs(l.y - b.y) <= tol);
    if (!line) { line = { y: b.y, cells: [] }; lines.push(line); }
    line.cells.push(b);
  }
  const anchors = columnAnchors(lines.map(l => l.cells), 0.2);
  const rows = rowsFromLines(lines, anchors);
  return { cols: Math.max(1, anchors.length), rows };
}

function columnAnchors(cellLists, minFrac) {
  const anchors = [];
  for (const cells of cellLists) for (const c of cells) {
    const mid = (c.x + c.x2) / 2;
    const a = anchors.find(a => Math.abs(a.mid - mid) <= 12);
    if (a) { a.sum += mid; a.n++; a.mid = a.sum / a.n; } else anchors.push({ mid, sum: mid, n: 1 });
  }
  const need = Math.max(2, Math.ceil(cellLists.length * minFrac));
  return anchors.filter(a => a.n >= need).sort((a, b) => a.mid - b.mid);
}

function rowsFromLines(lines, anchors) {
  if (!anchors.length) return lines.map(l => [l.cells.map(c => c.text).join(' ')]);
  const gapAvg = anchors.length > 1 ? (anchors[anchors.length - 1].mid - anchors[0].mid) / (anchors.length - 1) : 0;
  const tol = Math.max(14, gapAvg * 0.5);
  const out = [];
  for (const l of lines) {
    const row = new Array(anchors.length).fill('');
    for (const c of l.cells) {
      const mid = (c.x + c.x2) / 2;
      let best = 0, bestD = Infinity;
      anchors.forEach((a, i) => { const d = Math.abs(a.mid - mid); if (d < bestD) { bestD = d; best = i; } });
      const idx = best;
      row[idx] = row[idx] ? row[idx] + ' ' + c.text : c.text;
    }
    const filled = row.filter(Boolean).length;
    // a line that fills one cell right under the previous row is usually wrapped
    // text from the same table cell: merge it instead of creating a new row.
    if (out.length && filled <= 1 && l.cells.length <= 1) {
      let merged = false;
      row.forEach((v, i) => { if (v) { out[out.length - 1][i] = out[out.length - 1][i] ? out[out.length - 1][i] + ' ' + v : v; merged = true; } });
      if (merged) continue;
    }
    if (row.some(v => v && v.trim())) out.push(row);
  }
  return out;
}

export function detectTableBlocks(page) {
  const lines = page.lines.filter(l => l.cells && l.cells.length);
  const multiIdx = [];
  lines.forEach((l, i) => { if (l.cells.length >= 2) multiIdx.push(i); });
  if (!multiIdx.length) return [];

  // group multi-cell lines into runs, tolerating up to two wrapped-text lines between them
  const runs = [];
  let start = multiIdx[0], prev = multiIdx[0];
  for (let k = 1; k < multiIdx.length; k++) {
    const i = multiIdx[k];
    if (i - prev <= 3) { prev = i; }
    else { runs.push([start, prev]); start = i; prev = i; }
  }
  runs.push([start, prev]);

  const blocks = [];
  for (const [a, b] of runs) {
    const multiLines = lines.slice(a, b + 1).filter(l => l.cells.length >= 2);
    if (multiLines.length < 2) continue;
    const anchors = columnAnchors(multiLines.map(l => l.cells), 0.4);
    if (anchors.length < 2) continue;
    const rows = rowsFromLines(lines.slice(a, b + 1), anchors);
    if (rows.length >= 2) blocks.push({ cols: anchors.length, rows, y: lines[a].y });
  }
  return blocks.sort((x, y) => x.y - y.y);
}

function setCell(ws, r, c, text) {
  const addr = XLSX.utils.encode_cell({ r, c });
  const v = (text == null ? '' : String(text)).trim();
  if (v === '') { ws[addr] = { t: 's', v: '' }; return; }
  const m = /^-?(\d{1,3}(?:,\d{3})+|\d{1,15})(\.\d+)?$/.exec(v);
  if (m && !/^-?0\d/.test(v)) {
    // store as a real number but keep the exact number of decimals the source
    // showed, so 250.00 stays 250.00 on screen and still sums in Excel.
    const dec = m[2] ? m[2].length - 1 : 0;
    const thousands = m[1].indexOf(',') >= 0;
    let z = thousands ? '#,##0' : '0';
    if (dec) z += '.' + '0'.repeat(dec);
    ws[addr] = { t: 'n', v: Number(v.replace(/,/g, '')), z };
  } else {
    ws[addr] = { t: 's', v };   // keeps leading zeros, Arabic-Indic digits, text
  }
}

export function gridToWorkbook(grids) {
  const wb = XLSX.utils.book_new();
  grids.forEach((g, i) => {
    const ws = {};
    const rows = g.rows.length ? g.rows : [['']];
    const ncols = Math.max(g.cols || 1, ...rows.map(r => r.length));
    rows.forEach((row, r) => {
      for (let c = 0; c < ncols; c++) setCell(ws, r, c, row[c] || '');
    });
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, rows.length - 1), c: Math.max(0, ncols - 1) } });
    const widths = [];
    for (let c = 0; c < ncols; c++) {
      let w = 8;
      for (const row of rows) w = Math.max(w, Math.min(50, ((row[c] || '').length + 2) * 1.1));
      widths.push({ wch: Math.round(w) });
    }
    ws['!cols'] = widths;
    const name = (g.name || ('Page ' + (i + 1))).replace(/[\\/?*\[\]:]/g, ' ').slice(0, 28) || ('Sheet' + (i + 1));
    XLSX.utils.book_append_sheet(wb, ws, name);
  });
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

export async function pdfToExcel(file, opts = {}, cb = () => {}) {
  const data = new Uint8Array(await file.arrayBuffer());
  cb(0.05, 'status.extracting');
  const { pages, doc } = await extractPages(data, (n, t) => cb(0.05 + 0.5 * n / t, 'status.pages', { n, t }));
  const grids = [];
  const notes = [];
  let scannedPages = 0, tablePages = 0;

  for (const page of pages) {
    let rows = [], cols = 1;
    if (page.charCount < 15) {
      scannedPages++;
      cb(0.55, 'status.ocr');
      const canvas = await pageToCanvas(doc, page.num, 2);
      const words = await ocrWords(canvas, opts.ocrLang || 'ara+eng');
      const g = gridFromBoxes(words.map(w => ({ text: w.text, x: w.x0 / 2, x2: w.x1 / 2, y: w.y0 / 2, h: (w.y1 - w.y0) / 2 })));
      rows = g.rows; cols = g.cols;
    } else {
      const blocks = detectTableBlocks(page);
      if (blocks.length) {
        tablePages++;
        cols = Math.max(...blocks.map(b => b.cols));
        blocks.forEach((b, i) => {
          if (i) rows.push(new Array(cols).fill(''));
          b.rows.forEach(r => { const row = r.slice(); while (row.length < cols) row.push(''); rows.push(row); });
        });
      } else {
        cols = 1;
        rows = page.lines.map(l => [l.text]);
        notes.push({ key: 'note.noTable', page: page.num });
      }
    }
    grids.push({ name: 'Page ' + page.num, cols, rows, page: page.num });
  }

  if (scannedPages) notes.push({ key: 'note.scanned', count: scannedPages });
  if (tablePages) notes.push({ key: 'note.tablesFound', pages: tablePages });
  cb(0.9, 'status.building');
  const blob = gridToWorkbook(grids);
  return { blob, filename: baseName(file.name) + '.xlsx', notes, grids };
}

/* ---------------- OCR ---------------- */
let _worker = null, _workerLang = null;

function tessPaths() {
  return {
    workerPath: new URL('../vendor/tesseract/worker.min.js', import.meta.url).href,
    corePath: new URL('../vendor/tesseract/', import.meta.url).href,
    langPath: new URL('../vendor/tessdata', import.meta.url).href
  };
}

export async function getOcrWorker(lang, logger) {
  const L = lang || 'ara+eng';
  if (_worker && _workerLang === L) return _worker;
  if (_worker) { try { await _worker.terminate(); } catch (e) { } _worker = null; }
  _worker = await Tesseract.createWorker(L, 1, {
    ...tessPaths(), gzip: true, logger: logger || (() => { }), errorHandler: e => console.warn('ocr', e)
  });
  _workerLang = L;
  return _worker;
}

export async function ocrWords(image, lang, logger) {
  const worker = await getOcrWorker(lang, logger);
  const res = await worker.recognize(image, {}, { text: true, blocks: true });
  const d = res.data || {};
  let words = d.words || [];
  if ((!words || !words.length) && d.blocks) {
    words = [];
    for (const b of d.blocks) for (const p of (b.paragraphs || [])) for (const l of (p.lines || [])) for (const w of (l.words || [])) words.push(w);
  }
  words.forEach(w => { if (w.bbox) { w.x0 = w.bbox.x0; w.y0 = w.bbox.y0; w.x1 = w.bbox.x1; w.y1 = w.bbox.y1; } });
  return words;
}

// Free image clean-up before OCR: upscale small images, grayscale, stretch contrast, light sharpen.
export function prepForOcr(bmp) {
  const long = Math.max(bmp.width, bmp.height);
  const k = long < 2000 ? Math.min(3, 2400 / long) : long > 4200 ? 4200 / long : 1;
  const w = Math.round(bmp.width * k), h = Math.round(bmp.height * k);
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d', { willReadFrequently: true });
  g.fillStyle = '#fff'; g.fillRect(0, 0, w, h);
  g.imageSmoothingQuality = 'high';
  g.drawImage(bmp, 0, 0, w, h);
  const im = g.getImageData(0, 0, w, h), d = im.data, hist = new Uint32Array(256);
  for (let i = 0; i < d.length; i += 4) { const y = (d[i] * 299 + d[i + 1] * 587 + d[i + 2] * 114) / 1000 | 0; d[i] = y; hist[y]++; }
  const n = w * h; let lo = 0, hi = 255, a = 0;
  for (; lo < 255; lo++) { a += hist[lo]; if (a > n * 0.01) break; }
  a = 0; for (; hi > 0; hi--) { a += hist[hi]; if (a > n * 0.01) break; }
  if (hi - lo < 40) { lo = 0; hi = 255; }
  const sc = 255 / (hi - lo);
  for (let i = 0; i < d.length; i += 4) { let v = (d[i] - lo) * sc; v = v < 0 ? 0 : v > 255 ? 255 : v; d[i] = d[i + 1] = d[i + 2] = v; d[i + 3] = 255; }
  // remove long table rules (thin dark lines) so they are not read as characters
  const TH = 140, dark = (x, y) => d[(y * w + x) * 4] < TH;
  const minH = Math.max(40, w * 0.04), minV = Math.max(60, h * 0.035);
  for (let y = 0; y < h; y++) {
    let x = 0;
    while (x < w) {
      if (!dark(x, y)) { x++; continue; }
      let e = x; while (e < w && dark(e, y)) e++;
      if (e - x >= minH) for (let k = x; k < e; k++) { d[(y * w + k) * 4] = 255; }
      x = e;
    }
  }
  for (let x = 0; x < w; x++) {
    let y = 0;
    while (y < h) {
      if (!dark(x, y)) { y++; continue; }
      let e = y; while (e < h && dark(x, e)) e++;
      if (e - y >= minV) for (let k = y; k < e; k++) { d[(k * w + x) * 4] = 255; }
      y = e;
    }
  }
  for (let i = 0; i < d.length; i += 4) { d[i + 1] = d[i + 2] = d[i]; }
  g.putImageData(im, 0, 0);
  return c;
}

export async function ocrDocument(file, kind, lang, cb = () => {}) {
  const notes = [];
  const langUsed = lang || 'ara+eng';
  cb(0.05, 'status.reading');
  let images = [];
  if (kind === 'pdf') {
    const data = new Uint8Array(await file.arrayBuffer());
    const doc = await openPdf(data);
    for (let n = 1; n <= doc.numPages; n++) {
      cb(0.05 + 0.6 * n / doc.numPages, 'status.pages', { n, t: doc.numPages });
      images.push(await pageToCanvas(doc, n, 2.2));
    }
  } else {
    const bmp = await createImageBitmap(file);
    images.push(prepForOcr(bmp));
  }

  const worker = await getOcrWorker(langUsed, m => {
    if (m.status === 'recognizing text') cb(0.65 + 0.3 * (m.progress || 0), 'status.ocr');
  });

  const pages = [];
  for (const img of images) {
    const res = await worker.recognize(img, {}, { text: true, blocks: true });
    const d = res.data || {};
    let words = d.words || [];
    if ((!words || !words.length) && d.blocks) {
      words = [];
      for (const b of d.blocks) for (const p of (b.paragraphs || [])) for (const l of (p.lines || [])) for (const w of (l.words || [])) words.push(w);
    }
    words = words.map(w => ({ text: w.text, confidence: w.confidence, x0: (w.bbox || {}).x0, y0: (w.bbox || {}).y0, x1: (w.bbox || {}).x1, y1: (w.bbox || {}).y1 }));
    pages.push({ text: d.text || '', words, confidence: d.confidence || 0 });
  }

  const uncertain = [];
  for (const p of pages) for (const w of p.words) if ((w.confidence || 0) < 70 && (w.text || '').trim()) uncertain.push(w.text.trim());

  cb(0.95, 'status.building');
  return { pages, uncertain, notes, langUsed };
}

export async function ocrToTxt(file, kind, lang, cb) {
  const r = await ocrDocument(file, kind, lang, cb);
  const text = r.pages.map(p => p.text).join('\n\n');
  return {
    blob: new Blob([text], { type: 'text/plain;charset=utf-8' }),
    filename: baseName(file.name) + '.txt',
    notes: r.notes, uncertain: r.uncertain, text
  };
}

export async function ocrToDocx(file, kind, lang, cb) {
  const r = await ocrDocument(file, kind, lang, cb);
  const { Document, Packer, Paragraph, TextRun, AlignmentType } = docx;
  const children = [];
  r.pages.forEach((p, pi) => {
    const lines = (p.text || '').split('\n');
    for (const line of lines) {
      if (!line.trim()) { children.push(new Paragraph({ children: [] })); continue; }
      const rtl = isArabicText(line);
      children.push(new Paragraph({
        bidirectional: rtl,
        alignment: rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
        children: [new TextRun({ text: line, rightToLeft: rtl, size: 24, font: 'Arial' })]
      }));
    }
    if (pi < r.pages.length - 1) children.push(new Paragraph({ children: [], pageBreakBefore: true }));
  });
  const doc = new Document({ sections: [{ properties: {}, children }] });
  const blob = await Packer.toBlob(doc);
  return { blob, filename: baseName(file.name) + '-ocr.docx', notes: r.notes, uncertain: r.uncertain };
}

/* ---------------- PDF -> Word ---------------- */
export async function pdfToDocx(file, opts = {}, cb = () => {}) {
  const data = new Uint8Array(await file.arrayBuffer());
  cb(0.05, 'status.extracting');
  const { pages, doc: pdf } = await extractPages(data, (n, t) => cb(0.05 + 0.55 * n / t, 'status.pages', { n, t }));
  const { Document, Packer, Paragraph, TextRun, ImageRun, AlignmentType, PageBreak } = docx;
  const children = [];
  const notes = [];
  let imagePages = 0;

  for (const page of pages) {
    if (page.charCount < 15) {
      imagePages++;
      cb(0.6, 'status.rendering');
      const canvas = await pageToCanvas(pdf, page.num, 2);
      const png = new Uint8Array(await (await canvasToBlob(canvas, 'image/png')).arrayBuffer());
      const widthPt = 468; // usable width in a Word A4 page (6.5in)
      const heightPt = Math.round(widthPt * canvas.height / canvas.width);
      children.push(new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new ImageRun({ data: png, transformation: { width: widthPt, height: heightPt }, type: 'png' })]
      }));
      notes.push({ key: 'note.pageAsImage', page: page.num });
    } else {
      for (const line of page.lines) {
        const bold = /bold|black|heavy/i.test(line.items.map(i => i.font).join(' '));
        const italic = /italic|oblique/i.test(line.items.map(i => i.font).join(' '));
        const sizeHalf = Math.max(12, Math.round((line.size || 11) * 2));
        const runs = (line.readCells || (line.rtl ? line.cells.slice().reverse() : line.cells)).map(c => new TextRun({
          text: c.text + ' ',
          bold, italics: italic, size: sizeHalf, rightToLeft: line.rtl, font: 'Arial'
        }));
        children.push(new Paragraph({
          bidirectional: line.rtl,
          alignment: line.rtl ? AlignmentType.RIGHT : AlignmentType.LEFT,
          spacing: { after: 40 },
          children: runs
        }));
      }
    }
    if (page.num < pages.length) children.push(new Paragraph({ children: [new PageBreak()] }));
  }
  if (imagePages) notes.push({ key: 'note.scannedPages', count: imagePages });
  cb(0.9, 'status.building');
  const d = new Document({ sections: [{ properties: {}, children }] });
  const blob = await Packer.toBlob(d);
  return { blob, filename: baseName(file.name) + '.docx', notes };
}

/* ---------------- PDF -> PowerPoint ---------------- */
export async function pdfToPptx(file, opts = {}, cb = () => {}) {
  const data = new Uint8Array(await file.arrayBuffer());
  const doc = await openPdf(data);
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  const first = await doc.getPage(1);
  const vp = first.getViewport({ scale: 1 });
  const ratio = vp.width / vp.height;
  const W = 10, H = Math.round((10 / ratio) * 1000) / 1000;
  pptx.defineLayout({ name: 'PDFPAGE', width: W, height: H });
  pptx.layout = 'PDFPAGE';
  for (let n = 1; n <= doc.numPages; n++) {
    cb(0.05 + 0.85 * n / doc.numPages, 'status.pages', { n, t: doc.numPages });
    const canvas = await pageToCanvas(doc, n, 2);
    const slide = pptx.addSlide();
    slide.addImage({ data: canvas.toDataURL('image/jpeg', 0.92), x: 0, y: 0, w: W, h: H });
  }
  const blob = await pptx.write({ outputType: 'blob' });
  return { blob, filename: baseName(file.name) + '.pptx', notes: [{ key: 'note.pptxImage' }] };
}

/* ---------------- PDF -> images ---------------- */
export async function pdfToImages(file, opts = {}, cb = () => {}) {
  const dpi = parseInt(opts.dpi || '200', 10);
  const type = opts.imageType === 'jpg' ? 'image/jpeg' : 'image/png';
  const extn = opts.imageType === 'jpg' ? 'jpg' : 'png';
  const data = new Uint8Array(await file.arrayBuffer());
  const doc = await openPdf(data);
  const zip = new JSZip();
  for (let n = 1; n <= doc.numPages; n++) {
    cb(0.05 + 0.9 * n / doc.numPages, 'status.pages', { n, t: doc.numPages });
    const canvas = await pageToCanvas(doc, n, dpi / 72);
    const blob = await canvasToBlob(canvas, type, 0.92);
    zip.file(`${baseName(file.name)}-page-${String(n).padStart(3, '0')}.${extn}`, blob);
  }
  const out = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
  return { blob: out, filename: baseName(file.name) + `-${extn}.zip`, notes: [{ key: 'note.zip', dpi }] };
}

/* ---------------- Word -> PDF / txt ---------------- */
export async function docxToPdf(file, opts = {}, cb = () => {}) {
  cb(0.1, 'status.reading');
  const buf = await file.arrayBuffer();
  const r = await mammoth.convertToHtml({ arrayBuffer: buf }, {
    styleMap: [
      "p[style-name='Heading 1'] => h1:fresh",
      "p[style-name='Heading 2'] => h2:fresh",
      "p[style-name='Heading 3'] => h3:fresh"
    ]
  });
  const html = `<style>
    h1{font-size:20pt;margin:.6em 0 .3em} h2{font-size:16pt;margin:.6em 0 .3em} h3{font-size:13pt;margin:.5em 0 .2em}
    p{margin:.45em 0;line-height:1.7;font-size:11.5pt}
    table{border-collapse:collapse;width:100%;margin:.6em 0} td,th{border:1px solid #999;padding:4px 6px;font-size:10.5pt}
    img{max-width:100%} ul,ol{margin:.4em 0 .4em 1.2em}
    body{font-family:"Segoe UI",Tahoma,"Noto Naskh Arabic",Arial,sans-serif;color:#111}
  </style><div dir="auto">${r.value || '<p></p>'}</div>`;
  cb(0.5, 'status.rendering');
  const { blob, pages } = await htmlToPdfBlob(html, { width: 794, scale: 2, margin: 40 });
  const notes = [{ key: 'note.imagePdf', pages }];
  if (r.messages && r.messages.length) notes.push({ key: 'note.docxWarnings', count: r.messages.length });
  return { blob, filename: baseName(file.name) + '.pdf', notes };
}

export async function docxToTxt(file) {
  const buf = await file.arrayBuffer();
  const r = await mammoth.extractRawText({ arrayBuffer: buf });
  return { blob: new Blob([r.value || ''], { type: 'text/plain;charset=utf-8' }), filename: baseName(file.name) + '.txt', notes: [], text: r.value };
}

/* ---------------- Excel -> PDF / CSV ---------------- */
export async function xlsxToPdf(file, opts = {}, cb = () => {}) {
  cb(0.1, 'status.reading');
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  let html = `<style>
    body{font-family:"Segoe UI",Tahoma,"Noto Naskh Arabic",Arial,sans-serif;color:#111}
    h2{font-size:13pt;margin:0 0 6px} table{border-collapse:collapse;margin:0 0 18px}
    td,th{border:1px solid #bbb;padding:3px 6px;font-size:9.5pt;white-space:pre-wrap;vertical-align:top}
    tr:first-child td{background:#f2f4f8;font-weight:600}
  </style>`;
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: false });
    if (!rows.length) continue;
    const ncols = Math.max(...rows.map(r => r.length));
    html += `<h2>${escapeHtml(name)}</h2><table>`;
    rows.forEach((row, ri) => {
      html += '<tr>';
      for (let c = 0; c < ncols; c++) {
        const v = row[c] == null ? '' : String(row[c]);
        html += `<td>${escapeHtml(v)}</td>`;
      }
      html += '</tr>';
    });
    html += '</table>';
  }
  cb(0.6, 'status.rendering');
  const width = 1123;
  const { blob, pages } = await htmlToPdfBlob(html, { width, landscape: true, scale: 2, margin: 20 });
  return { blob, filename: baseName(file.name) + '.pdf', notes: [{ key: 'note.imagePdf', pages }] };
}

export async function xlsxToCsv(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  if (wb.SheetNames.length === 1) {
    const csv = XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]]);
    return { blob: new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' }), filename: baseName(file.name) + '.csv', notes: [] };
  }
  const zip = new JSZip();
  for (const name of wb.SheetNames) {
    zip.file(name.replace(/[\\/?*\[\]:]/g, '_') + '.csv', '\ufeff' + XLSX.utils.sheet_to_csv(wb.Sheets[name]));
  }
  const blob = await zip.generateAsync({ type: 'blob' });
  return { blob, filename: baseName(file.name) + '-csv.zip', notes: [{ key: 'note.multiSheet' }] };
}

/* ---------------- PowerPoint -> PDF ---------------- */
const EMU = 12700; // EMU per point

function attr(el, name) { return el && el.getAttribute(name); }
function px(el, tag) { return Array.from(el.getElementsByTagName(tag)); }

export async function pptxToPdf(file, opts = {}, cb = () => {}) {
  cb(0.05, 'status.reading');
  const buf = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buf);
  const parser = new DOMParser();

  const presXml = await zip.file('ppt/presentation.xml').async('string');
  const pres = parser.parseFromString(presXml, 'application/xml');
  const sldSz = pres.getElementsByTagName('p:sldSz')[0];
  const cx = parseFloat(attr(sldSz, 'cx') || '9144000');
  const cy = parseFloat(attr(sldSz, 'cy') || '6858000');
  const slideWpt = cx / EMU, slideHpt = cy / EMU;

  const presRelsXml = await zip.file('ppt/_rels/presentation.xml.rels').async('string');
  const presRels = parser.parseFromString(presRelsXml, 'application/xml');
  const relMap = {};
  for (const rel of px(presRels, 'Relationship')) relMap[attr(rel, 'Id')] = attr(rel, 'Target');

  const slideIds = px(pres, 'p:sldId').map(s => relMap[attr(s, 'r:id')]).filter(Boolean);
  const notes = [];
  const scalePx = 96 / 72;
  const widthPx = Math.round(slideWpt * scalePx);
  let html = `<style>
    body{margin:0;font-family:"Segoe UI",Tahoma,"Noto Naskh Arabic",Arial,sans-serif;color:#111}
    .slide{position:relative;background:#fff;overflow:hidden;border-bottom:1px solid #ddd}
    .shape{position:absolute;overflow:hidden;white-space:pre-wrap;line-height:1.25}
    .shape img{position:absolute;inset:0;width:100%;height:100%;object-fit:contain}
  </style>`;

  let idx = 0;
  for (const target of slideIds) {
    idx++;
    cb(0.05 + 0.8 * idx / slideIds.length, 'status.pages', { n: idx, t: slideIds.length });
    const path = target.startsWith('/') ? target.slice(1) : 'ppt/' + target.replace(/^\.\.\//, '');
    const f = zip.file(path);
    if (!f) continue;
    const xml = await f.async('string');
    const slide = parser.parseFromString(xml, 'application/xml');

    const relPath = path.replace(/([^/]+)$/, '_rels/$1.rels');
    const srelFile = zip.file(relPath);
    const srels = {};
    if (srelFile) {
      const sx = parser.parseFromString(await srelFile.async('string'), 'application/xml');
      for (const rel of px(sx, 'Relationship')) srels[attr(rel, 'Id')] = attr(rel, 'Target');
    }

    html += `<div class="slide" style="width:${widthPx}px;height:${Math.round(slideHpt * scalePx)}px">`;

    for (const sp of px(slide, 'p:sp')) {
      const xfrm = sp.getElementsByTagName('a:xfrm')[0];
      if (!xfrm) continue;
      const off = xfrm.getElementsByTagName('a:off')[0];
      const ext = xfrm.getElementsByTagName('a:ext')[0];
      const x = (parseFloat(attr(off, 'x') || 0) / EMU) * scalePx;
      const y = (parseFloat(attr(off, 'y') || 0) / EMU) * scalePx;
      const w = (parseFloat(attr(ext, 'cx') || 0) / EMU) * scalePx;
      const h = (parseFloat(attr(ext, 'cy') || 0) / EMU) * scalePx;
      const paras = px(sp, 'a:p');
      let inner = '';
      for (const p of paras) {
        const pPr = p.getElementsByTagName('a:pPr')[0];
        const algn = attr(pPr, 'algn') || '';
        const align = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'just' ? 'justify' : 'left';
        let line = '';
        for (const r of px(p, 'a:r')) {
          const t = r.getElementsByTagName('a:t')[0];
          const rPr = r.getElementsByTagName('a:rPr')[0];
          if (!t) continue;
          const sz = parseFloat(attr(rPr, 'sz') || '1800') / 100;
          const bold = attr(rPr, 'b') === '1' ? 'font-weight:700;' : '';
          const italic = attr(rPr, 'i') === '1' ? 'font-style:italic;' : '';
          const color = (rPr && rPr.getElementsByTagName('a:srgbClr')[0]) ? '#' + attr(rPr.getElementsByTagName('a:srgbClr')[0], 'val') : '';
          const text = t.textContent || '';
          line += `<span style="font-size:${sz * scalePx}px;${bold}${italic}${color ? 'color:' + color + ';' : ''}">${escapeHtml(text)}</span>`;
        }
        inner += `<div style="text-align:${align}">${line || '&nbsp;'}</div>`;
      }
      if (inner) html += `<div class="shape" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px">${inner}</div>`;
    }

    for (const pic of px(slide, 'p:pic')) {
      const xfrm = pic.getElementsByTagName('a:xfrm')[0];
      const off = xfrm && xfrm.getElementsByTagName('a:off')[0];
      const ext = xfrm && xfrm.getElementsByTagName('a:ext')[0];
      const blip = pic.getElementsByTagName('a:blip')[0];
      const rid = blip ? attr(blip, 'r:embed') : null;
      if (!rid || !srels[rid]) continue;
      const tgt = srels[rid].startsWith('/') ? srels[rid].slice(1) : 'ppt/' + srels[rid].replace(/^\.\.\//, '');
      const media = zip.file(tgt);
      if (!media) continue;
      const b64 = await media.async('base64');
      const extn = (tgt.split('.').pop() || 'png').toLowerCase();
      const mime = extn === 'jpg' || extn === 'jpeg' ? 'image/jpeg' : extn === 'gif' ? 'image/gif' : 'image/png';
      const x = (parseFloat(attr(off, 'x') || 0) / EMU) * scalePx;
      const y = (parseFloat(attr(off, 'y') || 0) / EMU) * scalePx;
      const w = (parseFloat(attr(ext, 'cx') || 0) / EMU) * scalePx;
      const h = (parseFloat(attr(ext, 'cy') || 0) / EMU) * scalePx;
      html += `<div class="shape" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px"><img src="data:${mime};base64,${b64}"></div>`;
    }
    html += '</div>';
  }

  cb(0.9, 'status.rendering');
  const { blob, pages } = await htmlToPdfBlob(html, { width: widthPx, landscape: slideWpt > slideHpt, scale: 2 });
  notes.push({ key: 'note.pptxReconstructed', pages });
  return { blob, filename: baseName(file.name) + '.pdf', notes };
}

/* ---------------- images -> PDF ---------------- */
export async function imageToPdf(files, opts = {}, cb = () => {}) {
  const { PDFDocument } = PDFLib;
  const pdf = await PDFDocument.create();
  const list = Array.isArray(files) ? files : [files];
  for (let i = 0; i < list.length; i++) {
    cb(0.1 + 0.8 * i / list.length, 'status.building');
    const f = list[i];
    const bytes = new Uint8Array(await f.arrayBuffer());
    const isPng = /png$/i.test(f.type || f.name);
    const img = isPng ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes);
    const wPt = img.width * 0.75, hPt = img.height * 0.75;
    const A4 = [595.28, 841.89];
    const scale = Math.min(1, Math.min((A4[0] - 36) / wPt, (A4[1] - 36) / hPt));
    const page = pdf.addPage([A4[0], A4[1]]);
    const w = wPt * scale, h = hPt * scale;
    page.drawImage(img, { x: (A4[0] - w) / 2, y: (A4[1] - h) / 2, width: w, height: h });
  }
  const out = await pdf.save();
  const name = list.length === 1 ? baseName(list[0].name) + '.pdf' : 'images-' + Date.now() + '.pdf';
  return { blob: new Blob([out], { type: 'application/pdf' }), filename: name, notes: [] };
}

/* ---------------- dispatcher ---------------- */
export async function convert(file, kind, target, opts = {}, cb = () => {}) {
  if (target === 'xlsx') return pdfToExcel(file, opts, cb);
  if (target === 'docx' && kind === 'pdf') return pdfToDocx(file, opts, cb);
  if (target === 'pptx') return pdfToPptx(file, opts, cb);
  if (target === 'png' || target === 'jpg') return pdfToImages(file, { ...opts, imageType: target }, cb);
  if (target === 'ocr-txt') return ocrToTxt(file, kind, opts.ocrLang, cb);
  if (target === 'ocr-docx') return ocrToDocx(file, kind, opts.ocrLang, cb);
  if (target === 'pdf' && kind === 'docx') return docxToPdf(file, opts, cb);
  if (target === 'pdf' && kind === 'xlsx') return xlsxToPdf(file, opts, cb);
  if (target === 'pdf' && kind === 'pptx') return pptxToPdf(file, opts, cb);
  if (target === 'pdf' && kind === 'image') return imageToPdf(opts.files || [file], opts, cb);
  if (target === 'txt' && kind === 'docx') return docxToTxt(file, opts, cb);
  if (target === 'csv' && kind === 'xlsx') return xlsxToCsv(file, opts, cb);
  throw new Error('Unsupported conversion: ' + kind + ' -> ' + target);
}
