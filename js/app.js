import { applyI18n, setLang, getLang, t } from './i18n.js';
import { convert, targetsFor, gridToWorkbook } from './converters.js';
import { fmtSize, downloadBlob, baseName, ext } from './util.js';

/* ---------------- state ---------------- */
const state = { files: [], results: [], busy: false, lang: 'ar' };
window.__fm = state;   // test hook: read-only view for the automated browser tests
const MAX_FILES = 5, MAX_BYTES = 25 * 1024 * 1024, DAILY_CONV = 10, DAILY_OCR = 3;

const NOTES = {
  ar: {
    'note.noTable': 'صفحة {page}: لم أجد أعمدة واضحة، فوضعت كل سطر في صف واحد.',
    'note.tablesFound': 'عدد الصفحات التي حُدد فيها جدول: {pages}. النص خارج الجدول لم يُدرج في Excel.',
    'note.scanned': '{count} صفحة كانت صوراً ممسوحة، فاستخدمت OCR لقراءتها.',
    'note.pageAsImage': 'صفحة {page} كانت صورة ممسوحة، فوضعتها كصورة داخل ملف Word.',
    'note.scannedPages': '{count} صفحة صورة أُدرجت كصور.',
    'note.pptxImage': 'كل صفحة PDF صارت شريحة PowerPoint كصورة. النص داخل الشرائح غير قابل للتحرير.',
    'note.zip': 'ملف مضغوط يحتوي صفحة لكل صورة بدقة {dpi} DPI.',
    'note.imagePdf': 'الـ PDF الناتج صور عالية الدقة ({pages} صفحة): الشكل مطابق تقريباً لكن النص غير قابل للتحديد. للحصول على نص قابل للتحديد استخدم الطباعة ← حفظ كـ PDF.',
    'note.docxWarnings': 'تحذيرات تنسيق من محوّل Word: {count} (لا تؤثر على النص).',
    'note.multiSheet': 'الملف يحتوي أكثر من ورقة، فصُدّرت كل ورقة في CSV منفصل داخل ZIP.',
    'note.pptxReconstructed': 'أُعيد بناء الشرائح من نصها وصورها داخل المتصفح ({pages} صفحة). التنسيق قريب وليس مطابقاً تماماً.',
    'note.ocrUncertain': 'عدد الكلمات منخفضة الثقة: {count}'
  },
  en: {
    'note.noTable': 'Page {page}: no clear columns found, so each line became one row.',
    'note.tablesFound': 'Pages with a detected table: {pages}. Text outside the table is not in the Excel file.',
    'note.scanned': '{count} page(s) were scans, read with OCR.',
    'note.pageAsImage': 'Page {page} was a scan, inserted as an image inside the Word file.',
    'note.scannedPages': '{count} scanned page(s) inserted as images.',
    'note.pptxImage': 'Each PDF page became a PowerPoint slide as an image. Text inside the slides is not editable.',
    'note.zip': 'Zip file with one image per page at {dpi} DPI.',
    'note.imagePdf': 'The resulting PDF is high-resolution images ({pages} page(s)): the look is close, but text is not selectable. For selectable text use Print → Save as PDF.',
    'note.docxWarnings': 'Word conversion warnings: {count} (they do not affect the text).',
    'note.multiSheet': 'The workbook has several sheets, so each sheet was exported as a separate CSV inside a zip.',
    'note.pptxReconstructed': 'Slides rebuilt from their text and images in the browser ({pages} page(s)). Close, not pixel-identical.',
    'note.ocrUncertain': 'Low-confidence words: {count}'
  }
};
function noteText(n) {
  const dict = NOTES[getLang()] || NOTES.en;
  let s = dict[n.key] || n.key;
  for (const k in n) if (k !== 'key') s = s.replace('{' + k + '}', n[k]);
  return s;
}

/* ---------------- limits ---------------- */
function todayKey() { return new Date().toISOString().slice(0, 10); }
function stats() {
  let s;
  try { s = JSON.parse(localStorage.getItem('fm_stats') || '{}'); } catch (e) { s = {}; }
  if (s.date !== todayKey()) s = { date: todayKey(), conv: 0, ocr: 0 };
  return s;
}
function bump(kind) {
  const s = stats();
  if (kind === 'ocr') s.ocr++; else s.conv++;
  localStorage.setItem('fm_stats', JSON.stringify(s));
}

/* ---------------- file handling ---------------- */
function kindOf(file) {
  const e = ext(file.name);
  if (e === 'pdf') return 'pdf';
  if (e === 'docx') return 'docx';
  if (e === 'xlsx' || e === 'xls') return 'xlsx';
  if (e === 'pptx') return 'pptx';
  if (['jpg', 'jpeg', 'png', 'webp'].includes(e)) return 'image';
  return null;
}

async function addFiles(list) {
  const incoming = Array.from(list);
  for (const f of incoming) {
    if (state.files.length >= MAX_FILES) { alert(t('drop.tooMany')); break; }
    const k = kindOf(f);
    if (!k) { alert(t('drop.unsupported') + f.name); continue; }
    if (f.size > MAX_BYTES) { alert(t('drop.tooBig') + f.name); continue; }
    state.files.push({ file: f, kind: k });
  }
  renderQueue();
}

function renderQueue() {
  const q = document.getElementById('queue');
  q.hidden = state.files.length === 0;
  q.innerHTML = '';
  state.files.forEach((it, i) => {
    const div = document.createElement('div');
    div.className = 'qitem';
    div.innerHTML = `<span class="meta">${it.kind.toUpperCase()}</span>
      <span class="name">${it.file.name}</span>
      <span class="meta" dir="ltr">${fmtSize(it.file.size)}</span>
      <button class="x" data-i="${i}" aria-label="remove">×</button>`;
    q.appendChild(div);
  });
  q.querySelectorAll('.x').forEach(b => b.onclick = () => { state.files.splice(+b.dataset.i, 1); renderQueue(); });
  refreshTargets();
}

function refreshTargets() {
  const sel = document.getElementById('target');
  const btn = document.getElementById('convertBtn');
  const kinds = [...new Set(state.files.map(f => f.kind))];
  if (!kinds.length) { sel.innerHTML = ''; sel.disabled = true; btn.disabled = true; return; }
  const kind = kinds[0];
  const opts = targetsFor(kind);
  sel.innerHTML = opts.map(([v, label]) => `<option value="${v}">${label}</option>`).join('');
  sel.disabled = kinds.length > 1 && !(kinds.length === 1 || kinds.every(k => k === 'image'));
  btn.disabled = false;
  onTargetChange();
}

function onTargetChange() {
  const v = document.getElementById('target').value;
  const isOcr = v === 'ocr-txt' || v === 'ocr-docx';
  document.getElementById('ocrLangField').hidden = !isOcr;
  document.getElementById('dpiField').hidden = !(v === 'png' || v === 'jpg');
}

/* ---------------- progress ---------------- */
function setProgress(frac, key, vars) {
  document.getElementById('progress').hidden = false;
  document.getElementById('barFill').style.width = Math.round(Math.max(0, Math.min(1, frac)) * 100) + '%';
  document.getElementById('progressText').textContent = t(key, vars);
}
function hideProgress() { setTimeout(() => { document.getElementById('progress').hidden = true; }, 800); }

/* ---------------- run ---------------- */
async function run() {
  if (state.busy || !state.files.length) return;
  const target = document.getElementById('target').value;
  const isOcr = target === 'ocr-txt' || target === 'ocr-docx';
  const st = stats();
  if (st.conv >= DAILY_CONV) { alert(t('limit.daily')); return; }
  if (isOcr && st.ocr >= DAILY_OCR) { alert(t('limit.ocr')); return; }

  state.busy = true;
  const btn = document.getElementById('convertBtn');
  btn.disabled = true;
  btn.innerHTML = `<span class="spinner"></span> ${t('busy')}`;
  const out = document.getElementById('results');
  out.innerHTML = '';
  state.results = [];

  const opts = {
    ocrLang: document.getElementById('ocrLang').value,
    dpi: document.getElementById('dpi').value
  };

  try {
    const groups = groupJobs(state.files, target);
    for (const job of groups) {
      setProgress(0.02, 'status.reading');
      try {
        const res = await convert(job.primary, job.kind, target, { ...opts, files: job.files }, (f, k, v) => setProgress(f, k, v));
        bump(isOcr ? 'ocr' : 'conv');
        const item = {
          id: 'r' + Date.now() + Math.random().toString(36).slice(2, 6),
          name: job.primary.name, kind: job.kind, target,
          blob: res.blob, filename: res.filename,
          notes: res.notes || [], uncertain: res.uncertain || [], grids: res.grids || null,
          text: res.text || ''
        };
        state.results.push(item);
        renderResult(item);
        await saveHistory(item);
      } catch (err) {
        console.error(err);
        const div = document.createElement('div');
        div.className = 'result';
        div.innerHTML = `<h4>${job.primary.name}</h4><p class="err">${t('conv.failed')}: ${String(err && err.message || err)}</p>`;
        out.appendChild(div);
      }
    }
    setProgress(1, 'conv.done');
  } finally {
    state.busy = false;
    btn.disabled = false;
    btn.textContent = t('controls.go');
    hideProgress();
    renderHistory();
  }
}

// group: all images -> one PDF; otherwise one file per job
function groupJobs(files, target) {
  if (target === 'pdf' && files.every(f => f.kind === 'image')) {
    return [{ primary: files[0].file, kind: 'image', files: files.map(f => f.file) }];
  }
  return files.map(f => ({ primary: f.file, kind: f.kind, files: [f.file] }));
}

/* ---------------- results UI ---------------- */
function renderResult(item) {
  const out = document.getElementById('results');
  const div = document.createElement('div');
  div.className = 'result';
  const url = URL.createObjectURL(item.blob);
  const isPdf = item.target === 'pdf' || item.target === 'png' || item.target === 'jpg';
  const resultExt = (item.filename.match(/\.([a-z0-9]+)$/i) || [, ''])[1].toLowerCase();
  const previewable = resultExt === 'pdf' || ['png', 'jpg', 'jpeg'].includes(resultExt);

  let previewHtml = '';
  if (item.grids) {
    previewHtml = `<p class="muted small">${t('res.editHint')}</p><div class="grid-wrap">${gridsToTable(item.grids)}</div>`;
  } else if (resultExt === 'txt' && item.text) {
    previewHtml = `<div class="preview-box"><pre style="white-space:pre-wrap;margin:0;font-size:.8rem;max-height:240px;overflow:auto">${item.text.slice(0, 4000).replace(/[<>&]/g, c => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;' }[c]))}</pre></div>`;
  }

  div.innerHTML = `
    <h4>${item.filename}</h4>
    <p class="muted small"><span dir="ltr">${fmtSize(item.blob.size)}</span></p>
    ${previewable ? `<div class="preview-grid">
      <div><div class="preview-label">${t('res.previewAfter')}</div>
        <div class="preview-box">${resultExt === 'pdf' ? `<iframe src="${url}#toolbar=0&navpanes=0" style="height:340px"></iframe>` : `<img src="${url}">`}</div></div>
      <div><div class="preview-label">${t('res.previewBefore')}</div>
        <div class="preview-box">${originalPreview(item)}</div></div>
    </div>` : ''}
    ${previewHtml}
    <ul class="notes">${item.notes.map(n => `<li>${noteText(n)}</li>`).join('')}
      ${item.uncertain && item.uncertain.length ? `<li>${t('res.uncertain')} ${item.uncertain.slice(0, 40).map(w => `<code>${w}</code>`).join(', ')}${item.uncertain.length > 40 ? ' …' : ''}</li>` : ''}
    </ul>
    <div class="actions">
      <button class="btn primary dl">${t('res.download')}</button>
      ${item.grids ? `<button class="btn saveGrid">${t('res.saveGrid')}</button>` : ''}
      <a class="btn ghost" href="${url}" target="_blank" rel="noopener">${t('res.openNew')}</a>
      <button class="btn ghost rm">${t('res.remove')}</button>
    </div>`;

  out.appendChild(div);
  div.querySelector('.dl').onclick = () => downloadBlob(item.blob, item.filename);
  div.querySelector('.rm').onclick = () => div.remove();
  if (item.grids) {
    div.querySelector('.saveGrid').onclick = () => {
      const grids = readGridsFromTable(div);
      const blob = gridToWorkbook(grids);
      downloadBlob(blob, item.filename);
    };
  }
}

function originalPreview(item) {
  if (item.kind === 'image') return `<span class="muted small">${item.name}</span>`;
  if (item.kind === 'pdf') {
    const src = item.originalUrl;
    if (!src) return `<span class="muted small">${item.name}</span>`;
    return `<iframe src="${src}#toolbar=0&navpanes=0" style="height:340px"></iframe>`;
  }
  return `<span class="muted small">${item.name}</span>`;
}

function gridsToTable(grids) {
  return grids.map(g => `
    <table class="edit" data-page="${g.page}" data-name="${g.name}">
      ${g.rows.map(row => `<tr>${g.rows[0] === row && false ? '' : ''}${row.map(c => `<td contenteditable="true">${(c || '').replace(/[<>&]/g, ch => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;' }[ch]))}</td>`).join('')}</tr>`).join('')}
    </table>`).join('');
}

function readGridsFromTable(container) {
  return Array.from(container.querySelectorAll('table.edit')).map(tb => {
    const rows = Array.from(tb.querySelectorAll('tr')).map(tr => Array.from(tr.querySelectorAll('td')).map(td => td.textContent));
    return { name: tb.dataset.name, page: +tb.dataset.page, cols: rows[0] ? rows[0].length : 1, rows };
  });
}

/* ---------------- history (IndexedDB, 1h TTL) ---------------- */
let dbp = null;
function db() {
  if (dbp) return dbp;
  dbp = new Promise((res, rej) => {
    const r = indexedDB.open('filemaster', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('conv', { keyPath: 'id' });
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
  return dbp;
}
async function saveHistory(item) {
  try {
    const d = await db();
    const tx = d.transaction('conv', 'readwrite');
    tx.objectStore('conv').put({ id: item.id, name: item.filename, kind: item.kind, target: item.target, size: item.blob.size, ts: Date.now(), blob: item.blob });
  } catch (e) { console.warn('history save failed', e); }
}
async function listHistory() {
  try {
    const d = await db();
    const tx = d.transaction('conv', 'readonly');
    const req = tx.objectStore('conv').getAll();
    return await new Promise(res => { req.onsuccess = () => res(req.result || []); req.onerror = () => res([]); });
  } catch (e) { return []; }
}
async function purgeHistory() {
  const d = await db();
  const items = await listHistory();
  const cutoff = Date.now() - 3600 * 1000;
  const old = items.filter(i => i.ts < cutoff);
  if (!old.length) return;
  const tx = d.transaction('conv', 'readwrite');
  old.forEach(i => tx.objectStore('conv').delete(i.id));
}
async function clearHistory() {
  const d = await db();
  d.transaction('conv', 'readwrite').objectStore('conv').clear();
  renderHistory();
}
async function renderHistory() {
  await purgeHistory();
  const items = (await listHistory()).sort((a, b) => b.ts - a.ts);
  const box = document.getElementById('historyBody');
  if (!items.length) { box.innerHTML = `<p class="muted small">${t('hist.empty')}</p>`; return; }
  box.innerHTML = `<div class="queue">${items.map(i => `
    <div class="qitem">
      <span class="meta">${i.target.toUpperCase()}</span>
      <span class="name">${i.name}</span>
      <span class="meta" dir="ltr">${fmtSize(i.size)}</span>
      <span class="meta">${new Date(i.ts).toLocaleTimeString(getLang() === 'ar' ? 'ar-EG' : 'en-GB')}</span>
      <button class="btn ghost dlh" data-id="${i.id}" style="padding:.2rem .6rem">${t('res.download')}</button>
    </div>`).join('')}</div>`;
  box.querySelectorAll('.dlh').forEach(b => b.onclick = async () => {
    const all = await listHistory();
    const it = all.find(x => x.id === b.dataset.id);
    if (it) downloadBlob(it.blob, it.name);
  });
}

/* ---------------- static sections ---------------- */
const LIMITS = {
  ar: [
    ['العمل بدون إنترنت', 'ok', 'بعد أول زيارة (تحتاج إنترنت لتحميل نحو 16 ميجابايت مرة واحدة) يعمل كل التحويل بدون إنترنت، بما فيه OCR عربي وإنجليزي. ثبّته من قائمة المتصفح.'],
    ['PDF → Excel (عربي/إنجليزي)', 'ok', 'يعمل مع الجداول ذات الأعمدة الواضحة. الجداول بدون خطوط أو المدمجة قد تحتاج تعديل في الشبكة القابلة للتحرير.'],
    ['PDF → Word', 'ok', 'نص قابل للتحرير مع الفقرات والخط العريض والمائل والحجم. التخطيط ليس مطابقاً تماماً، والصفحات الممسوحة تُدرج كصور.'],
    ['Word → PDF', 'partial', 'الـ PDF صور عالية الدقة: الشكل صحيح والعربية سليمة، لكن النص غير قابل للتحديد. للنسخة القابلة للتحديد استخدم الطباعة ← حفظ كـ PDF.'],
    ['Excel → PDF', 'partial', 'كل الأوراق تُطبع مع الحفاظ على الأرقام كما تظهر (بما فيها الأصفار البادئة)، لكن الـ PDF صور.'],
    ['PDF → PowerPoint', 'partial', 'كل صفحة تصبح شريحة كصورة. لا يمكن تحرير النص داخل الشرائح.'],
    ['PowerPoint → PDF', 'partial', 'إعادة بناء للنص والصور في المتصفح. قريب من الأصل وليس مطابقاً؛ الخطوط الخاصة تُستبدل.'],
    ['صور JPG/PNG → PDF', 'ok', 'مطابق للأصل، مع ملاءمة A4.'],
    ['PDF → صور', 'ok', 'دقة تختارها (150/200/300 DPI)، صفحة لكل صورة داخل ZIP.'],
    ['صور → نص (OCR)', 'partial', 'Tesseract عربي + إنجليزي. دقة جيدة على المسح النظيف، وتقل مع الصور المنخفضة الجودة. الكلمات غير المؤكدة تظهر للمراجعة.'],
    ['PDF ممسوح → Excel', 'partial', 'يُشغّل OCR ثم يحاول بناء أعمدة. الجداول المعقدة تحتاج مراجعة يدوية.'],
    ['استخراج الجداول من PDF', 'ok', 'بناء أعمدة من مواضع الكلمات. يظهر في شبكة قابلة للتعديل قبل التنزيل.'],
    ['تعديل البيانات قبل التنزيل', 'ok', 'كل خلية قابلة للتعديل داخل المتصفح، ثم تنزيل XLSX جديد.'],
    ['معاينة قبل/بعد', 'ok', 'معاينة PDF والصور مباشرة في الصفحة.'],
    ['حذف الملفات تلقائياً', 'ok', 'لا يوجد سيرفر: الملف يبقى في ذاكرة المتصفح، والسجل يُحذف بعد ساعة.'],
    ['ملفات ضخمة (100+ ميجا)', 'no', 'حد المتصفح 25 ميجابايت للملف. أكبر من ذلك يحتاج سيرفر مدفوع.'],
    ['دقة تخطيط مطابقة 100%', 'no', 'غير ممكنة بدون محرك مكتبي كامل (LibreOffice) على سيرفر. المتصفح يقارب ولا يطابق.'],
    ['PDF مطبوع من كروم/سفاري', 'partial', 'قد يخرج ترتيب الكلمات العربية مبعثراً لأن الملف نفسه يخزّن الحروف بترتيب بصري. ملفات Word وLibreOffice تُستخرج سليمة.']
  ],
  en: [
    ['Offline use', 'ok', 'After the first visit (needs internet once to download about 16 MB) every conversion works offline, including Arabic and English OCR. Install it from the browser menu.'],
    ['PDF → Excel (Arabic/English)', 'ok', 'Works on tables with clear columns. Borderless or merged tables may need edits in the editable grid.'],
    ['PDF → Word', 'ok', 'Editable text with paragraphs, bold/italic and size. Layout is close, not identical; scanned pages are embedded as images.'],
    ['Word → PDF', 'partial', 'The PDF is high-resolution images: the look and Arabic are right, but text is not selectable. For selectable text use Print → Save as PDF.'],
    ['Excel → PDF', 'partial', 'All sheets print with numbers exactly as displayed (including leading zeros), but the PDF is image-based.'],
    ['PDF → PowerPoint', 'partial', 'Each page becomes an image slide. Text inside slides cannot be edited.'],
    ['PowerPoint → PDF', 'partial', 'Text and images rebuilt in the browser. Close to the original, not identical; custom fonts are substituted.'],
    ['JPG/PNG → PDF', 'ok', 'Identical to the original, fitted to A4.'],
    ['PDF → images', 'ok', 'Your chosen DPI (150/200/300), one image per page in a zip.'],
    ['Images → text (OCR)', 'partial', 'Tesseract Arabic + English. Good on clean scans, weaker on low-quality photos. Low-confidence words are shown for review.'],
    ['Scanned PDF → Excel', 'partial', 'Runs OCR then tries to rebuild columns. Complex tables need manual review.'],
    ['Table extraction from PDF', 'ok', 'Columns built from word positions, shown in an editable grid before download.'],
    ['Edit data before download', 'ok', 'Every cell is editable in the browser, then a new XLSX downloads.'],
    ['Before/after preview', 'ok', 'PDF and image results preview in the page.'],
    ['Automatic file deletion', 'ok', 'There is no server: files stay in browser memory, history is deleted after one hour.'],
    ['Very large files (100+ MB)', 'no', 'Browser limit is 25 MB per file. Bigger needs a paid server.'],
    ['100% identical layout', 'no', 'Not possible without a full office engine (LibreOffice) on a server. The browser approximates.'],
    ['PDF printed from Chrome/Safari', 'partial', 'Arabic word order can come out scrambled because the PDF stores glyphs in visual order. Word/LibreOffice PDFs extract cleanly.']
  ]
};

const FAQ = {
  ar: [
    ['هل تُرفع ملفاتي إلى سيرفر؟', 'لا. كل التحويل يحدث داخل المتصفح بمكتبات JavaScript. لا يوجد سيرفر يستقبل الملفات، ولا يمكنني أنا رؤيتها.'],
    ['لماذا PDF الناتج من Word صور؟', 'لأن المتصفح لا يملك محرك طباعة مكتبي. تحويل النص العربي إلى PDF متجهي داخل المتصفح غير موثوق، فاخترت أن يكون الشكل صحيحاً بدل أن يكون النص مشوّهاً. للنسخة القابلة للتحديد استخدم الطباعة ← حفظ كـ PDF.'],
    ['هل الأرقام العربية تبقى كما هي؟', 'نعم، الأرقام الهندية (٠١٢٣) تُكتب كنص كما هي، والأصفار البادئة مثل 0012 لا تتحول إلى 12.'],
    ['ما حدود الخطة المجانية؟', '10 تحويلات يومياً، ملف حتى 25 ميجابايت، و3 عمليات OCR يومياً. الحدود مطبقة في المتصفح.'],
    ['هل يوجد دفع؟', 'لا يوجد الآن. لا وسيلة دفع موصولة ولن تُخصم أي مبالغ. الباقات المدفوعة ستُعلن بأسعارها قبل تفعيلها.'],
    ['هل الكود ملكي؟', 'نعم، الكود كامل في مستودع GitHub باسمك، بدون خدمات مدفوعة.']
  ],
  en: [
    ['Are my files uploaded anywhere?', 'No. All conversion runs in your browser with JavaScript libraries. There is no server receiving files, and I cannot see them.'],
    ['Why is the PDF from Word image-based?', 'The browser has no office print engine. Turning Arabic text into a vector PDF in-browser is unreliable, so I chose correct appearance over broken text. For selectable text use Print → Save as PDF.'],
    ['Do Arabic digits stay intact?', 'Yes. Arabic-Indic digits (٠١٢٣) are written as text unchanged, and leading zeros like 0012 are never turned into 12.'],
    ['What are the free limits?', '10 conversions per day, files up to 25 MB, and 3 OCR runs per day. Limits are enforced in the browser.'],
    ['Is there payment?', 'Not now. No payment method is connected and nothing is charged. Paid tiers will be announced with prices before they open.'],
    ['Do I own the code?', 'Yes. The full code is in a GitHub repository under your account, with no paid services.']
  ]
};

function renderLimits() {
  const rows = LIMITS[getLang()] || LIMITS.en;
  document.getElementById('limitsBody').innerHTML = rows.map(([name, status, note]) => {
    const label = status === 'ok' ? (getLang() === 'ar' ? 'يعمل' : 'Works')
      : status === 'partial' ? (getLang() === 'ar' ? 'جزئي' : 'Partial')
        : (getLang() === 'ar' ? 'غير مدعوم' : 'Not supported');
    return `<tr><td>${name}</td><td><span class="tag ${status}">${label}</span></td><td class="muted">${note}</td></tr>`;
  }).join('');
}
function renderFaq() {
  const rows = FAQ[getLang()] || FAQ.en;
  document.getElementById('faqBody').innerHTML = rows.map(([q, a]) => `<details><summary>${q}</summary><p>${a}</p></details>`).join('');
}

async function renderAccuracy() {
  const box = document.getElementById('accuracyBody');
  try {
    const r = await fetch('tests/results.json', { cache: 'no-store' });
    if (!r.ok) throw new Error('no results');
    const data = await r.json();
    const kpis = data.kpis || [];
    box.innerHTML = `
      <p class="muted small">${data.generatedAt ? (getLang() === 'ar' ? 'تاريخ التشغيل: ' : 'Run at: ') + new Date(data.generatedAt).toLocaleString(getLang() === 'ar' ? 'ar-EG' : 'en-GB', { dateStyle: 'medium', timeStyle: 'short' }) : ''}</p>
      <div class="acc-summary">${kpis.map(k => `<div class="acc-kpi"><b>${k.value}</b><span>${getLang() === 'ar' ? k.labelAr : k.label}</span></div>`).join('')}</div>
      <div class="table-wrap"><table class="limits-table">
        <thead><tr><th>${getLang() === 'ar' ? 'الاختبار' : 'Test'}</th><th>${getLang() === 'ar' ? 'المقياس' : 'Metric'}</th><th>${getLang() === 'ar' ? 'النتيجة' : 'Result'}</th></tr></thead>
        <tbody>${(data.tests || []).map(x => `<tr><td>${getLang() === 'ar' ? x.nameAr || x.name : x.name}</td><td class="muted">${x.metric}</td><td>${x.value}${x.detail ? `<div class="muted small">${x.detail}</div>` : ''}</td></tr>`).join('')}</tbody>
      </table></div>`;
  } catch (e) {
    box.innerHTML = `<p class="muted small">${t('acc.error')}</p>`;
  }
}

/* ---------------- boot ---------------- */
function switchLang() {
  const next = getLang() === 'ar' ? 'en' : 'ar';
  setLang(next);
  applyI18n();
  renderLimits(); renderFaq(); renderAccuracy(); renderHistory();
  refreshTargets();
  renderQueue();
}

function init() {
  setLang('ar');
  applyI18n();
  renderLimits(); renderFaq(); renderAccuracy(); renderHistory();

  const drop = document.getElementById('drop');
  const input = document.getElementById('fileInput');
  drop.onclick = () => input.click();
  drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') input.click(); };
  input.onchange = () => { addFiles(input.files); input.value = ''; };
  ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', e => { if (e.dataTransfer && e.dataTransfer.files) addFiles(e.dataTransfer.files); });

  document.getElementById('target').onchange = onTargetChange;
  document.getElementById('convertBtn').onclick = run;
  document.getElementById('clearBtn').onclick = () => { state.files = []; state.results = []; renderQueue(); document.getElementById('results').innerHTML = ''; };
  document.getElementById('histClear').onclick = clearHistory;
  document.getElementById('langBtn').onclick = switchLang;

  setInterval(() => { purgeHistory().then(renderHistory); }, 5 * 60 * 1000);
}

init();
