'use strict';
/*
 * PDF enhancer (scan cleanup + optional OCR). No AI, no API key.
 *   pdftoppm (poppler) -> page images
 *   ImageMagick convert -> deskew, white balance, sharpen, optional gray / black-and-white
 *   tesseract (optional) -> searchable text layer
 *   qpdf (OCR mode only) -> join the per-page PDFs
 * In clean mode the final PDF is written here (one JPEG per page), so nothing else is needed.
 */
const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const { execFile } = require('child_process');
const capture = (cmd, args) => new Promise(res => execFile(cmd, args, { timeout: 60000, maxBuffer: 4e6 }, (e, so) => res(e ? '' : String(so))));

const DPIS = [150, 200, 300];
const COLORS = ['keep', 'gray', 'bw'];
const LANGS = { eng: 'eng', hin: 'hin', 'eng+hin': 'eng+hin' };

function jpegSize(buf) {
  let i = 2;
  while (i < buf.length) {
    if (buf[i] !== 0xff) { i++; continue; }
    const m = buf[i + 1];
    if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { h: buf.readUInt16BE(i + 5), w: buf.readUInt16BE(i + 7), comps: buf[i + 9] };
    i += 2 + buf.readUInt16BE(i + 2);
  }
  throw new Error('bad jpeg');
}

/* a minimal PDF: one full-page JPEG per page */
function jpegsToPdf(pages, dpi) {
  const objs = [], add = s => { objs.push(s); return objs.length; };
  const catalog = add(null), pagesObj = add(null), kids = [];
  for (const p of pages) {
    const { w, h, comps } = jpegSize(p), wp = (w * 72 / dpi).toFixed(2), hp = (h * 72 / dpi).toFixed(2);
    const img = add(Buffer.concat([Buffer.from('<< /Type /XObject /Subtype /Image /Width ' + w + ' /Height ' + h + ' /ColorSpace /' + (comps === 1 ? 'DeviceGray' : 'DeviceRGB') + ' /BitsPerComponent 8 /Filter /DCTDecode /Length ' + p.length + ' >>\nstream\n'), p, Buffer.from('\nendstream')]));
    const content = 'q ' + wp + ' 0 0 ' + hp + ' 0 0 cm /Im0 Do Q';
    const cont = add(Buffer.from('<< /Length ' + content.length + ' >>\nstream\n' + content + '\nendstream'));
    const page = add('<< /Type /Page /Parent ' + pagesObj + ' 0 R /MediaBox [0 0 ' + wp + ' ' + hp + '] /Resources << /XObject << /Im0 ' + img + ' 0 R >> >> /Contents ' + cont + ' 0 R >>');
    kids.push(page + ' 0 R');
  }
  objs[catalog - 1] = '<< /Type /Catalog /Pages ' + pagesObj + ' 0 R >>';
  objs[pagesObj - 1] = '<< /Type /Pages /Kids [' + kids.join(' ') + '] /Count ' + kids.length + ' >>';
  const parts = [Buffer.from('%PDF-1.4\n')], offs = []; let pos = parts[0].length;
  objs.forEach((o, i) => {
    const b = Buffer.concat([Buffer.from((i + 1) + ' 0 obj\n'), Buffer.isBuffer(o) ? o : Buffer.from(o), Buffer.from('\nendobj\n')]);
    offs.push(pos); pos += b.length; parts.push(b);
  });
  let xref = 'xref\n0 ' + (objs.length + 1) + '\n0000000000 65535 f \n';
  offs.forEach(o => { xref += String(o).padStart(10, '0') + ' 00000 n \n'; });
  parts.push(Buffer.from(xref + 'trailer\n<< /Size ' + (objs.length + 1) + ' /Root 1 0 R >>\nstartxref\n' + pos + '\n%%EOF\n'));
  return Buffer.concat(parts);
}

/* page ka tilt (degrees) nikalo: ink pixels ko alag alag angle par project karke sabse "line jaisa" angle chuno */
function estimateSkew(pgm) {
  if (pgm.slice(0, 2).toString() !== 'P5') return 0;
  const m = /^P5\s+(\d+)\s+(\d+)\s+255\s/.exec(pgm.slice(0, 40).toString('latin1'));
  if (!m) return 0;
  const w = +m[1], h = +m[2], off = m[0].length, px = pgm.subarray(off, off + w * h);
  const sorted = Uint8Array.from(px).sort(), med = sorted[sorted.length >> 1], thr = med * 0.8;
  const xs = [], ys = [];
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (px[y * w + x] < thr) { xs.push(x); ys.push(y); }
  if (xs.length < 300 || xs.length > w * h * 0.5) return 0;               // khali ya bahut kala page: mat chhedo
  const score = deg => {
    const t = deg * Math.PI / 180, c = Math.cos(t), s = Math.sin(t), bins = new Float64Array(h * 2 + w + 8), o = w + 4;
    for (let i = 0; i < xs.length; i++) bins[Math.round(ys[i] * c + xs[i] * s) + o]++;
    let sc = 0; for (let i = 1; i < bins.length; i++) { const d = bins[i] - bins[i - 1]; sc += d * d; } return sc;
  };
  let best = 0, bs = -1; const base = score(0);
  for (let d = -6; d <= 6.0001; d += 0.1) { const sc = score(d); if (sc > bs) { bs = sc; best = d; } }
  if (Math.abs(best) < 0.3 || bs < base * 1.15) return 0;                 // saaf farak nahi, to rotate nahi
  return best;
}

function flattenArgs(inFile, outFile, dpi) {
  /* paper ka rang / roshni barabar karo, kaagaz safed, text kala */
  return [inFile, '-auto-orient', '(', '+clone', '-blur', '0x' + Math.round(dpi / 10), ')', '-compose', 'divide_src', '-composite', '-level', '0%,88%', '-strip', '-quality', '95', outFile];
}
function finishArgs(inFile, outFile, color, angle, up) {
  const a = [inFile, '-background', 'white'];
  if (angle) a.push('-rotate', String(angle), '+repage');
  const us = up ? '0x1.4+2.2+0.02' : '0x1.1+1.2+0.02';          /* upscale hui image me zyada sharpen */
  if (color === 'bw') a.push('-colorspace', 'Gray', '-normalize', '-threshold', '75%');
  else if (color === 'gray') a.push('-colorspace', 'Gray', '-normalize', '-sigmoidal-contrast', '5,50%', '-unsharp', us);
  else a.push('-sigmoidal-contrast', '5,52%', '-unsharp', us);
  a.push('-strip', '-quality', '90', outFile);
  return a;
}

async function enhancePdf({ input, workDir, mode, dpi, color, lang, maxPages, run, onProgress }) {
  dpi = DPIS.includes(+dpi) ? +dpi : 200; color = COLORS.includes(color) ? color : 'keep'; lang = LANGS[lang] || 'eng';
  const ocr = mode === 'ocr';
  const raw = path.join(workDir, 'raw'); await fsp.mkdir(raw);
  const info = await capture('pdfinfo', [input]), pm = /Pages:\s+(\d+)/.exec(info), total = Math.min(pm ? +pm[1] : 1, maxPages);
  if (!total) throw new Error('PDF me koi page nahi mila.');
  /* har page me image ki asli resolution (dpi) dekho: usi par render karo, phir Lanczos se bada karo (poppler ka bilinear blur nahi) */
  const nativeDpi = async pg => {
    const t = await capture('pdfimages', ['-list', '-f', String(pg), '-l', String(pg), input]); let best = 0;
    for (const ln of t.split('\n').slice(2)) { const c = ln.trim().split(/\s+/); const xp = +c[12]; if (Number.isFinite(xp) && xp > best) best = xp; }
    return best;
  };
  const files = [];
  for (let pg = 1; pg <= total; pg++) {
    const nd = await nativeDpi(pg), useNative = nd >= 72 && nd < dpi * 0.92, rdpi = useNative ? Math.round(nd) : dpi;
    const base = path.join(raw, 'p' + String(pg).padStart(4, '0'));
    const r = await run('pdftoppm', ['-r', String(rdpi), '-jpeg', '-jpegopt', 'quality=97', '-f', String(pg), '-l', String(pg), '-singlefile', input, base], { timeout: 240000, cwd: workDir });
    if (r.code !== 0) throw Object.assign(new Error('pdftoppm failed: ' + r.stderr.slice(-300)), { tool: 'pdftoppm', r });
    if (useNative) {
      const big = base + '.jpg', up = base + '_u.jpg';
      const z = await run('convert', [big, '-filter', 'Lanczos', '-resize', (dpi / rdpi * 100).toFixed(2) + '%', '-quality', '97', up], { timeout: 120000, cwd: workDir });
      if (z.code !== 0) throw Object.assign(new Error('convert failed: ' + z.stderr.slice(-300)), { tool: 'convert', r: z });
      await fsp.rm(big, { force: true }); await fsp.rename(up, big);
    }
    files.push({ f: base + '.jpg', up: useNative });
  }
  const done = [], outs = [];
  for (let i = 0; i < files.length; i++) {
    onProgress && onProgress(i + 1, files.length);
    const src = files[i].f, n4 = String(i + 1).padStart(4, '0'), fl = path.join(workDir, 'f' + n4 + '.jpg'), th = path.join(workDir, 't' + n4 + '.pgm'), cl = path.join(workDir, 'c' + n4 + '.jpg');
    const f1 = await run('convert', flattenArgs(src, fl, dpi), { timeout: 120000, cwd: workDir });
    if (f1.code !== 0) throw Object.assign(new Error('convert failed: ' + f1.stderr.slice(-300)), { tool: 'convert', r: f1 });
    await fsp.rm(src, { force: true });
    let angle = 0;
    const f2 = await run('convert', [fl, '-colorspace', 'Gray', '-resize', '700x700', 'pgm:' + th], { timeout: 60000, cwd: workDir });
    if (f2.code === 0) { try { angle = estimateSkew(await fsp.readFile(th)); } catch (e) { angle = 0; } }
    await fsp.rm(th, { force: true });
    const c = await run('convert', finishArgs(fl, cl, color, angle, files[i].up), { timeout: 120000, cwd: workDir });
    if (c.code !== 0) throw Object.assign(new Error('convert failed: ' + c.stderr.slice(-300)), { tool: 'convert', r: c });
    await fsp.rm(fl, { force: true });
    if (ocr) {
      const base = path.join(workDir, 'o' + String(i + 1).padStart(4, '0'));
      const t = await run('tesseract', [cl, base, '-l', lang, '--dpi', String(dpi), 'pdf'], { timeout: 180000, cwd: workDir });
      if (t.code !== 0) throw Object.assign(new Error('tesseract failed: ' + t.stderr.slice(-300)), { tool: 'tesseract', r: t });
      outs.push(base + '.pdf'); await fsp.rm(cl, { force: true });
    } else done.push(await fsp.readFile(cl)), await fsp.rm(cl, { force: true });
  }
  const out = path.join(workDir, 'enhanced.pdf');
  if (ocr) {
    const q = await run('qpdf', ['--empty', '--pages', ...outs, '--', out], { timeout: 120000, cwd: workDir });
    if (q.code !== 0 && q.code !== 3) throw Object.assign(new Error('qpdf failed'), { tool: 'qpdf', r: q });
  } else await fsp.writeFile(out, jpegsToPdf(done, dpi));
  return { out, pages: files.length };
}

module.exports = { enhancePdf, jpegsToPdf, jpegSize, estimateSkew };
