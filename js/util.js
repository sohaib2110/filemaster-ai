// Shared helpers. No network, no uploads: everything runs in the page.
export const AR_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/g;

export function arabicRatio(s) {
  if (!s) return 0;
  const letters = (s.match(/[\p{L}\p{N}]/gu) || []).length;
  const ar = (s.match(AR_RE) || []).length;
  return letters ? ar / letters : 0;
}
export function isArabicText(s) { return arabicRatio(s) > 0.4; }

// Arabic-Indic (٠-٩) and Eastern Persian (۰-۹) digits, and ASCII digits.
export const DIGITS = {
  arabicIndic: /[\u0660-\u0669]/,
  persian: /[\u06F0-\u06F9]/,
  ascii: /[0-9]/
};
export function hasLeadingZero(s) {
  if (typeof s !== 'string') return false;
  const t = s.trim();
  return /^0[0-9]/.test(t) || /^[\u0660-\u0669\u06F0-\u06F9]0/.test(t) || /^0+[1-9]/.test(t);
}

export function fmtSize(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / 1024 / 1024).toFixed(1) + ' MB';
}

export function readAsArrayBuffer(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = () => rej(r.error || new Error('read failed'));
    r.readAsArrayBuffer(file);
  });
}
export function readAsDataURL(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = () => rej(r.error || new Error('read failed'));
    r.readAsDataURL(file);
  });
}

export function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename; a.rel = 'noopener';
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
  return url;
}

export function canvasToBlob(canvas, type = 'image/png', quality = 0.92) {
  return new Promise((res, rej) => canvas.toBlob(b => b ? res(b) : rej(new Error('canvas encode failed')), type, quality));
}

export function baseName(name) { return (name || 'file').replace(/\.[^.]+$/, ''); }

export function ext(name) { const m = /\.([^.]+)$/.exec(name || ''); return m ? m[1].toLowerCase() : ''; }

// Render an HTML string to an image-based PDF. Used for Word/Excel/PPTX -> PDF,
// where the browser's own text engine gives correct Arabic shaping.
export async function htmlToPdfBlob(html, opts = {}) {
  const { width = 794, landscape = false, scale = 2, background = '#ffffff', margin = 0 } = opts;
  const holder = document.createElement('div');
  holder.setAttribute('dir', 'auto');
  holder.style.cssText = `position:absolute;left:0;top:0;z-index:-9999;pointer-events:none;width:${width}px;` +
    `background:${background};color:#111;padding:${margin}px;font-family:"Segoe UI",Tahoma,"Noto Naskh Arabic",Arial,sans-serif;`;
  holder.innerHTML = html;
  document.body.appendChild(holder);
  try {
    const canvas = await window.html2canvas(holder, {
      scale, backgroundColor: background, useCORS: true, logging: false,
      windowWidth: width, width, height: holder.scrollHeight
    });
    const { jsPDF } = window.jspdf;
    const pw = landscape ? 841.89 : 595.28;
    const ph = landscape ? 595.28 : 841.89;
    const pdf = new jsPDF({ unit: 'pt', format: 'a4', orientation: landscape ? 'landscape' : 'portrait', compress: true });
    const pageHeightPx = Math.max(1, Math.floor(canvas.width * (ph / pw)));
    let y = 0, first = true;
    while (y < canvas.height) {
      const h = Math.min(pageHeightPx, canvas.height - y);
      const slice = document.createElement('canvas');
      slice.width = canvas.width; slice.height = h;
      const ctx = slice.getContext('2d');
      ctx.fillStyle = background; ctx.fillRect(0, 0, slice.width, slice.height);
      ctx.drawImage(canvas, 0, y, canvas.width, h, 0, 0, canvas.width, h);
      if (!first) pdf.addPage();
      first = false;
      pdf.addImage(slice.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, pw, h * (pw / canvas.width));
      y += h;
    }
    return { blob: pdf.output('blob'), pages: pdf.getNumberOfPages() };
  } finally {
    holder.remove();
  }
}

export function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

export function pct(n) { return (Math.round(n * 1000) / 10) + '%'; }
