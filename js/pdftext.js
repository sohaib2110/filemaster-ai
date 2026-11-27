// PDF text extraction + table/column detection. Pure JS, no DOM needed except page rendering.
import { isArabicText, arabicRatio } from './util.js';

// Fix artefacts that PDF producers leave in Arabic text: presentation forms,
// combining marks placed before their base letter, and the reversed lam-alef
// ligature that shows up as "األ"/"اإل"/"اآل" instead of "الأ"/"الإ"/"الآ".
export function repairArabic(s) {
  if (!s || !/[\u0600-\u06FF]/.test(s)) return s;
  let t = s;
  if (/[\uFB50-\uFDFF\uFE70-\uFEFF]/.test(t)) t = t.normalize('NFKC');
  t = t.replace(/([\u064B-\u0652\u0670])([\u0621-\u064A])/g, '$2$1');
  t = t.replace(/األ/g, 'الأ').replace(/اإل/g, 'الإ').replace(/اآل/g, 'الآ');
  return t;
}

let _pdfjs = null;

export function setPdfjs(lib) { _pdfjs = lib; }

export async function getPdfjs() {
  if (_pdfjs) return _pdfjs;
  const lib = await import('../vendor/pdfjs/pdf.min.mjs');
  lib.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdfjs/pdf.worker.min.mjs', import.meta.url).href;
  _pdfjs = lib;
  return lib;
}

export async function openPdf(data) {
  const pdfjs = await getPdfjs();
  return pdfjs.getDocument({ data, isEvalSupported: false, useSystemFonts: true }).promise;
}


// Sort key along the reading direction. Zero-width items are positioning
// artefacts that sit exactly at the edge of the run they belong to, so they
// must land on that side of it.
function rightEdge(items, it) {
  const w = it.w || 0;
  const right = it.x + w;
  if (w > 0.6) return right;
  let k = right;
  for (const o of items) {
    const ow = o.w || 0;
    if (ow > 0.6 && o.x <= it.x + 0.5 && (o.x + ow) >= it.x - 0.5) k = Math.max(k, o.x + ow + 0.2);
  }
  return k;
}

function joinItems(items, rtl) {
  const its = items.slice().sort((a, b) => rtl ? rightEdge(items, b) - rightEdge(items, a) : a.x - b.x);
  let text = '', edge = null;
  for (const it of its) {
    const start = it.x, end = it.x + (it.w || 0);
    if (edge === null) text = it.str;
    else {
      const gap = rtl ? (edge - end) : (start - edge);
      text += (gap > Math.max(0.7, it.h * 0.2) ? ' ' : '') + it.str;
    }
    edge = rtl ? Math.min(edge === null ? start : edge, start) : Math.max(edge === null ? end : end, end);
  }
  return text;
}

function splitCells(items, rtl) {
  const ordered = items.slice().sort((a, b) => rtl ? rightEdge(items, b) - rightEdge(items, a) : a.x - b.x);
  const groups = [];
  let cur = null, edge = null;
  for (const it of ordered) {
    const start = it.x, end = it.x + (it.w || 0);
    const gap = cur === null ? 0 : (rtl ? (edge - end) : (start - edge));
    const thresh = Math.max(2.4, it.h * 1.15);
    if (cur === null || gap > thresh) {
      cur = { items: [it], x: start, x2: end, size: it.h, font: it.font };
      groups.push(cur);
      edge = rtl ? start : end;
    } else {
      cur.items.push(it);
      cur.x = Math.min(cur.x, start);
      cur.x2 = Math.max(cur.x2, end);
      edge = rtl ? Math.min(edge, start) : Math.max(edge, end);
    }
  }
  // each cell gets its own reading direction: a mostly-English cell inside an
  // Arabic line must not be reversed.
  return groups.map(g => {
    const joined = g.items.map(i => i.str).join('');
    const cellRtl = arabicRatio(joined) > 0.55;
    let txt = repairArabic(joinItems(g.items, cellRtl));
    // a sentence-final period often lands at the visual right edge of an
    // Arabic run; move it back to the end of the text.
    if (cellRtl) txt = txt.replace(/^([.،])(?=[\u0621-\u064A])/, '') + (/^[.،](?=[\u0621-\u064A])/.test(txt) ? txt[0] : '');
    return { x: g.x, x2: g.x2, size: g.size, font: g.font, items: g.items, text: txt };
  }).sort((a, b) => a.x - b.x);
}

function buildLines(items) {
  const sorted = items.slice().sort((a, b) => a.y - b.y || a.x - b.x);
  const lines = [];
  for (const it of sorted) {
    let line = null, bestD = Infinity;
    for (const l of lines) {
      const tol = Math.max(3, l.h * 0.55);
      const d = Math.abs(l.y - it.y);
      if (d <= tol && d < bestD) { bestD = d; line = l; }
    }
    if (!line) { line = { y: it.y, h: it.h, items: [] }; lines.push(line); }
    line.items.push(it);
    line.h = Math.max(line.h, it.h);
  }
  lines.sort((a, b) => a.y - b.y);
  for (const l of lines) {
    const joined = l.items.map(i => i.str).join('');
    l.rtl = arabicRatio(joined) > 0.55;
    l.cells = splitCells(l.items, l.rtl).map(c => ({ ...c, text: repairArabic(c.text) }));
    const avgLen = l.cells.reduce((s2, c) => s2 + c.text.length, 0) / Math.max(1, l.cells.length);
    const tableRow = l.cells.length >= 3 && avgLen < 45;
    const ordered = (l.rtl && !tableRow) ? l.cells.slice().reverse() : l.cells;
    if (l.rtl && ordered.length > 1 && /^[.،,;:!?\-]+$/.test(ordered[0].text.trim())) {
      ordered.push(ordered.shift());
    }
    l.readCells = ordered;
    if (tableRow) l.rtl = false;
    l.text = ordered.map(c => c.text).join(' ').replace(/\s+/g, ' ').trim();
    l.size = Math.max(...l.items.map(i => i.h));
  }
  return lines.filter(l => l.text.length);
}

export async function extractPages(data, onProgress) {
  const doc = await openPdf(data);
  const pages = [];
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n);
    const vp = page.getViewport({ scale: 1 });
    const tc = await page.getTextContent();
    const items = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const tr = it.transform;
      const size = Math.hypot(tr[2], tr[3]) || Math.abs(tr[3]) || 10;
      items.push({
        str: it.str.replace(/[\u0000-\u001f\u007f]/g, ''),
        x: tr[4],
        y: vp.height - tr[5],
        w: it.width || 0,
        h: size,
        font: it.fontName || ''
      });
    }
    const lines = buildLines(items);
    pages.push({
      num: n, width: vp.width, height: vp.height, lines,
      text: lines.map(l => l.text).join('\n'),
      charCount: lines.reduce((s, l) => s + l.text.replace(/\s/g, '').length, 0)
    });
    if (onProgress) onProgress(n, doc.numPages);
  }
  return { numPages: doc.numPages, pages, doc };
}

// Build a table grid from a page: clusters cell positions into columns.
export function buildGrid(page) {
  const lines = page.lines.filter(l => l.cells && l.cells.length);
  if (!lines.length) return { cols: 0, rows: [] };

  const anchors = [];
  for (const l of lines) {
    for (const c of l.cells) {
      const mid = (c.x + c.x2) / 2;
      let a = anchors.find(a => Math.abs(a.mid - mid) <= 14);
      if (a) { a.sum += mid; a.n++; a.mid = a.sum / a.n; }
      else anchors.push({ mid, sum: mid, n: 1 });
    }
  }
  const minRows = Math.max(2, Math.ceil(lines.length * 0.2));
  let cols = anchors.filter(a => a.n >= minRows).sort((a, b) => a.mid - b.mid);
  if (cols.length < 2) cols = anchors.sort((a, b) => a.mid - b.mid).slice(0, Math.max(1, Math.min(12, anchors.length)));

  const gapAvg = cols.length > 1
    ? cols.slice(1).reduce((s, c, i) => s + (c.mid - cols[i].mid), 0) / (cols.length - 1)
    : 0;
  const tol = Math.max(12, gapAvg * 0.45);

  const rows = [];
  for (const l of lines) {
    const row = new Array(cols.length).fill('');
    const ordered = l.rtl ? l.cells.slice().reverse() : l.cells;
    let lastIdx = -1;
    for (const c of ordered) {
      const mid = (c.x + c.x2) / 2;
      let best = -1, bestD = Infinity;
      cols.forEach((col, i) => { const d = Math.abs(col.mid - mid); if (d < bestD) { bestD = d; best = i; } });
      let idx = bestD <= tol ? best : -1;
      if (idx === -1) {
        // append to the nearest free column to the reading side
        idx = Math.max(0, best);
      }
      if (row[idx]) row[idx] += ' ' + c.text; else row[idx] = c.text;
      lastIdx = idx;
    }
    if (row.some(v => v && v.trim())) rows.push(row);
  }
  return { cols: cols.length, rows };
}

export async function pageToCanvas(doc, n, scale) {
  const page = await doc.getPage(n);
  const vp = page.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(vp.width);
  canvas.height = Math.ceil(vp.height);
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport: vp }).promise;
  return canvas;
}
