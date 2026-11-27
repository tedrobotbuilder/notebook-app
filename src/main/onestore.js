'use strict';
/**
 * Best-effort importer for OneNote section files (.one) and packages (.onepkg).
 *
 * IMPORTANT: this does NOT fully parse the MS-ONESTORE object graph. It
 * recovers what can be recovered reliably without it:
 *   - text, by looking for length-prefixed strings (the way OneNote stores
 *     RichEditTextUnicode / TextExtendedAscii property values),
 *   - embedded PNG and JPEG images.
 * Page boundaries, titles, layout, ink, tags and formatting are NOT recovered.
 * The original file is only ever read, never modified.
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');
const { execFile } = require('child_process');
const { parseSectionBuffer, UnsupportedFormatError } = require('./onenote-parser');

// guidFileType of a OneNote section file {7B5C52E4-D88C-4DA7-AEB1-5378D02996D3}
const GUID_ONE = Buffer.from('E4525C7B8CD8A74DAEB15378D02996D3', 'hex');
const MAX_FILE_BYTES = 1024 * 1024 * 1024; // 1 GB safety cap
const MAX_IMAGES = 300;
const MAX_CARVED_IMAGE = 8 * 1024 * 1024;
const MAX_CARVED_TOTAL = 60 * 1024 * 1024;
const MAX_CARVED_PARAGRAPHS = 20000;

const NOISE_EXACT = new Set([
  'calibri', 'calibri light', 'segoe ui', 'segoe print', 'arial', 'times new roman', 'cambria',
  'consolas', 'courier new', 'verdana', 'tahoma', 'georgia', 'wingdings', 'symbol', 'comic sans ms',
  'trebuchet ms', 'lucida console', 'microsoft sans serif', 'en-us', 'en-gb',
]);

function esc(s) {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// ---------- text recovery ----------

// Which script a UTF-16 code unit belongs to; 'N' = neutral (digits, spaces, punctuation), '' = implausible.
function scriptOf(u) {
  if (u === 0x20 || u === 0xa0 || u === 9 || u === 10 || u === 11 || u === 12 || u === 13) return 'N';
  if (u < 0x20 || (u >= 0x7f && u < 0xa0)) return '';
  if (u < 0x7f) return (u >= 0x30 && u <= 0x39) || !((u >= 65 && u <= 90) || (u >= 97 && u <= 122)) ? 'N' : 'L';
  if (u <= 0x24f) return 'L';
  if (u >= 0x370 && u <= 0x52f) return 'G'; // Greek / Cyrillic
  if (u >= 0x590 && u <= 0x6ff) return 'A'; // Hebrew / Arabic
  if (u >= 0x900 && u <= 0x97f) return 'D';
  if (u >= 0xe00 && u <= 0xe7f) return 'T';
  if (u >= 0x2000 && u <= 0x206f) return 'N';
  if (u >= 0x20a0 && u <= 0x20bf) return 'N';
  if (u >= 0x2190 && u <= 0x23ff) return 'N';
  if (u >= 0x25a0 && u <= 0x27bf) return 'N';
  if (u >= 0x3000 && u <= 0x303f) return 'N';
  if (u >= 0xff00 && u <= 0xffef) return 'N';
  if (u >= 0x3040 && u <= 0x30ff) return 'C'; // kana is grouped with CJK (Japanese mixes both)
  if (u >= 0x4e00 && u <= 0x9fff) return 'C';
  if (u >= 0xac00 && u <= 0xd7af) return 'K';
  return '';
}

function decodeUtf16(buf, start, byteLen) {
  const units = byteLen / 2;
  const counts = {};
  let scripted = 0;
  let out = '';
  for (let i = 0; i < units; i++) {
    const u = buf.readUInt16LE(start + i * 2);
    if (u >= 0xd800 && u <= 0xdbff) { // surrogate pair (emoji etc.)
      if (i + 1 >= units) return null;
      const lo = buf.readUInt16LE(start + (i + 1) * 2);
      if (lo < 0xdc00 || lo > 0xdfff) return null;
      out += String.fromCharCode(u, lo);
      i++;
      continue;
    }
    const sc = scriptOf(u);
    if (!sc) return null;
    if (sc !== 'N') { counts[sc] = (counts[sc] || 0) + 1; scripted++; }
    out += String.fromCharCode(u);
  }
  // Random binary rarely forms a string dominated by one script.
  if (scripted > 0) {
    const top = Math.max(...Object.values(counts));
    if (top / scripted < 0.8) return null;
    if (!counts.L && out.length < 4) return null; // very short non-Latin strings are mostly noise
  } else if (!/[0-9]/.test(out)) {
    return null;
  }
  return out;
}

function scanUtf16(buf) {
  const found = [];
  const n = buf.length;
  for (let p = 0; p + 8 <= n; p++) {
    if (buf[p + 2] !== 0 || buf[p + 3] !== 0) continue; // uint32 length must be < 65536
    const len = buf[p] | (buf[p + 1] << 8);
    if (len < 2 || (len & 1) || p + 4 + len > n) continue;
    const text = decodeUtf16(buf, p + 4, len);
    if (text !== null) {
      found.push({ pos: p, text });
      p += 3 + len;
    }
  }
  return found;
}

function scanAscii(buf) {
  const found = [];
  const n = buf.length;
  for (let p = 0; p + 8 <= n; p++) {
    if (buf[p + 2] !== 0 || buf[p + 3] !== 0) continue;
    const len = buf[p] | (buf[p + 1] << 8);
    if (len < 4 || p + 4 + len > n) continue;
    let ok = true, alnum = 0;
    for (let i = 0; i < len; i++) {
      const c = buf[p + 4 + i];
      if (c === 9 || c === 10 || c === 13 || (c >= 0x20 && c < 0x7f)) {
        if ((c >= 48 && c <= 57) || (c >= 65 && c <= 90) || (c >= 97 && c <= 122)) alnum++;
      } else { ok = false; break; }
    }
    if (!ok || alnum / len < 0.6) continue;
    found.push({ pos: p, text: buf.toString('latin1', p + 4, p + 4 + len) });
    p += 3 + len;
  }
  return found;
}

function isNoise(text) {
  const t = text.trim();
  if (!t) return true;
  if (!/[\p{L}\p{N}]/u.test(t)) return true;
  if (/^\{[0-9a-f-]{36}\}$/i.test(t)) return true;
  if (/^<\/?ifndf>/i.test(t) || /^<ifndf>/i.test(t)) return true;
  if (NOISE_EXACT.has(t.toLowerCase())) return true;
  return false;
}

const LINE_BREAKS = new RegExp('\\r\\n|\\r|\\x0b|[' + String.fromCharCode(0x2028, 0x2029) + ']', 'g');
const NBSP = new RegExp(String.fromCharCode(0xa0), 'g');

function recoverText(buf) {
  const all = scanUtf16(buf).concat(scanAscii(buf)).sort((a, b) => a.pos - b.pos);
  const seen = new Set();
  const out = [];
  for (const item of all) {
    const text = item.text.replace(LINE_BREAKS, '\n').replace(NBSP, ' ').trim();
    if (isNoise(text) || seen.has(text)) continue;
    seen.add(text);
    out.push(text);
  }
  return out;
}

// ---------- image recovery ----------

const PNG_SIG = Buffer.from('89504E470D0A1A0A', 'hex');

function carvePngs(buf) {
  const out = [];
  let i = 0;
  while ((i = buf.indexOf(PNG_SIG, i)) !== -1) {
    let p = i + 8, ok = false, first = true;
    while (p + 12 <= buf.length) {
      const len = buf.readUInt32BE(p);
      const type = buf.toString('latin1', p + 4, p + 8);
      if (!/^[A-Za-z]{4}$/.test(type) || len > 0x7fffffff || p + 12 + len > buf.length) break;
      if (first && type !== 'IHDR') break;
      first = false;
      p += 12 + len;
      if (type === 'IEND') { ok = true; break; }
    }
    if (ok) { out.push({ pos: i, mime: 'image/png', data: buf.subarray(i, p) }); i = p; } else { i += 8; }
  }
  return out;
}

function jpegEnd(buf, start) {
  let p = start + 2;
  while (p + 4 <= buf.length) {
    if (buf[p] !== 0xff) return -1;
    let m = buf[p + 1];
    while (m === 0xff && p + 2 < buf.length) { p++; m = buf[p + 1]; }
    if (m === 0xd9) return p + 2;
    if (m === 0x01 || (m >= 0xd0 && m <= 0xd7)) { p += 2; continue; }
    if (p + 4 > buf.length) return -1;
    const len = buf.readUInt16BE(p + 2);
    if (len < 2) return -1;
    p += 2 + len;
    if (m === 0xda) { // entropy-coded scan data
      while (p + 1 < buf.length) {
        if (buf[p] === 0xff) {
          const nx = buf[p + 1];
          if (nx === 0x00 || (nx >= 0xd0 && nx <= 0xd7)) { p += 2; continue; }
          if (nx === 0xff) { p++; continue; }
          break;
        }
        p++;
      }
    }
  }
  return -1;
}

function carveJpegs(buf) {
  const out = [];
  const sig = Buffer.from('FFD8FF', 'hex');
  let i = 0;
  while ((i = buf.indexOf(sig, i)) !== -1) {
    const end = jpegEnd(buf, i);
    if (end > i + 100) { out.push({ pos: i, mime: 'image/jpeg', data: buf.subarray(i, end) }); i = end; } else { i += 3; }
  }
  return out;
}

function recoverImages(buf) {
  const imgs = carvePngs(buf).concat(carveJpegs(buf)).sort((a, b) => a.pos - b.pos);
  const seen = new Set();
  const out = [];
  let total = 0;
  for (const im of imgs) {
    if (im.data.length < 60) continue;
    if (im.data.length > MAX_CARVED_IMAGE || total + im.data.length > MAX_CARVED_TOTAL) { out.truncated = true; continue; }
    const h = crypto.createHash('sha1').update(im.data).digest('hex');
    if (seen.has(h)) continue;
    seen.add(h);
    out.push(im);
    total += im.data.length;
    if (out.length >= MAX_IMAGES) { out.truncated = true; break; }
  }
  return out;
}

// ---------- public API ----------

function importOneBuffer(buf, name) {
  const warnings = [];
  if (buf.length < 1024) throw new Error('This file is too small to be a OneNote section.');
  if (!buf.subarray(0, 16).equals(GUID_ONE)) {
    warnings.push('The file header does not look like a OneNote 2010+ section file (it may be an older OneNote 2007 file, a notebook table of contents, or a different file type). Recovered content may be incomplete or wrong.');
  }
  let texts = recoverText(buf);
  const images = recoverImages(buf);
  if (texts.length > MAX_CARVED_PARAGRAPHS) {
    warnings.push('Only the first ' + MAX_CARVED_PARAGRAPHS + ' recovered text fragments were kept.');
    texts = texts.slice(0, MAX_CARVED_PARAGRAPHS);
  }
  if (images.truncated) warnings.push('This file holds more or larger pictures than can be loaded at once; some pictures were left out.');

  let html = '<p><em>Recovered automatically from “' + esc(name) + '”. Text and images were extracted; page layout, ink, tags and formatting were not. Order may differ from the original, and earlier revisions of edited text may appear. Tidy up as needed.</em></p>';
  for (const t of texts) {
    html += '<p>' + esc(t).split('\n').join('<br>') + '</p>';
  }
  if (images.length) {
    html += '<h2>Recovered images</h2>';
    for (const im of images) {
      html += '<p><img src="data:' + im.mime + ';base64,' + im.data.toString('base64') + '" style="width:50%"></p>';
    }
  }
  if (!texts.length && !images.length) warnings.push('No text or images could be recovered from this file.');
  const now = Date.now();
  return {
    name,
    warnings,
    stats: { paragraphs: texts.length, images: images.length },
    pages: [{ id: crypto.randomUUID(), title: 'Recovered content', html, created: now, modified: now }],
  };
}

function toSection(result) {
  return {
    id: crypto.randomUUID(),
    name: result.name,
    color: '#7b83eb',
    pages: result.pages,
  };
}

async function importOneFile(filePath) {
  const st = await fs.promises.stat(filePath);
  if (st.size > MAX_FILE_BYTES) throw new Error('File is larger than the 1 GB import limit.');
  const buf = await fs.promises.readFile(filePath);
  const base = path.basename(filePath);
  const name = base.replace(/\.one$/i, '');
  const warnings = [];
  try {
    const r = parseSectionBuffer(buf);
    if (!r.pages.length) throw new Error('The section contains no pages.');
    const now = Date.now();
    const pages = r.pages.map((p) => ({
      id: crypto.randomUUID(),
      title: p.title,
      level: p.level || 0,
      html: p.html,
      created: p.created || p.modified || now,
      modified: p.modified || p.created || now,
    }));
    for (const w of r.warnings) warnings.push(name + ': ' + w);
    if (r.skippedDeleted) warnings.push(name + ': ' + r.skippedDeleted + ' deleted page(s) were skipped.');
    return {
      sections: [{ id: crypto.randomUUID(), name, color: r.color || '#7b83eb', pages }],
      warnings,
      stats: { pages: pages.length },
    };
  } catch (err) {
    const why = err instanceof UnsupportedFormatError ? 'unsupported file format' : err.message;
    const r = importOneBuffer(buf, base);
    r.name = name;
    warnings.push(name + ': Pages could not be separated (' + why + '). Raw text and images were recovered into one page instead.');
    for (const w of r.warnings) warnings.push(name + ': ' + w);
    return { sections: [toSection(r)], warnings, stats: r.stats };
  }
}

function listOneFiles(dir) {
  const out = [];
  for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, ent.name);
    if (ent.isDirectory()) out.push(...listOneFiles(full));
    else if (/\.one$/i.test(ent.name)) out.push(full);
  }
  return out.sort();
}

function extractCab(src, dest) {
  return new Promise((resolve, reject) => {
    if (process.platform === 'win32') {
      execFile('expand', [src, '-F:*', dest], { windowsHide: true }, (err) => (err ? reject(new Error('Could not unpack the .onepkg file: ' + err.message)) : resolve()));
    } else {
      execFile('cabextract', ['-d', dest, src], (err) => (err ? reject(new Error('Unpacking .onepkg needs Windows “expand” or the cabextract tool.')) : resolve()));
    }
  });
}

async function importOnepkg(filePath) {
  const tmp = await fs.promises.mkdtemp(path.join(os.tmpdir(), 'notebook-onepkg-'));
  try {
    await extractCab(filePath, tmp);
    const files = listOneFiles(tmp);
    if (!files.length) throw new Error('No .one section files were found inside this package.');
    const sections = [];
    const warnings = [];
    for (const f of files) {
      const r = await importOneFile(f);
      sections.push(...r.sections);
      warnings.push(...r.warnings);
    }
    return { sections, warnings };
  } finally {
    fs.promises.rm(tmp, { recursive: true, force: true }).catch(() => {});
  }
}

module.exports = { importOneBuffer, importOneFile, importOnepkg, recoverText, recoverImages };
