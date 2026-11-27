'use strict';
/*
 * Keeps imported notebooks small enough for the editor window to load:
 *  - big pictures are shrunk (when a resizer is supplied: Electron's nativeImage)
 *  - after that, if the notebook still carries too many picture bytes, the largest pictures are replaced
 *    by a placeholder so the window never has to hold gigabytes of page data.
 */
const IMG_RE = /<img\b[^>]*?\bsrc="data:(image\/[a-z0-9.+-]+);base64,([A-Za-z0-9+/=]+)"[^>]*>/gi;
const SHRINK_ABOVE = 600 * 1024;      // only pictures bigger than this (decoded bytes) are re-encoded
const MAX_DIM = 1600;                 // longest side after shrinking
const TOTAL_BUDGET = 160 * 1024 * 1024; // total picture bytes (decoded) allowed in one import

const PLACEHOLDER = '<p><em>[Picture omitted: too large to import]</em></p>';

/** resizer(mime, buffer) -> { mime, data } | null */
function shrinkHtml(html, resizer, stats) {
  if (!resizer || html.indexOf('data:image/') < 0) return html;
  return html.replace(IMG_RE, (tag, mime, b64) => {
    const bytes = Math.floor(b64.length * 3 / 4);
    if (bytes < SHRINK_ABOVE || !/^image\/(png|jpe?g|bmp)$/i.test(mime)) return tag;
    let out = null;
    try { out = resizer(mime, Buffer.from(b64, 'base64'), MAX_DIM); } catch (_) { out = null; }
    if (!out || !out.data || out.data.length >= bytes * 0.95) return tag;
    if (stats) { stats.shrunk++; stats.savedBytes += bytes - out.data.length; }
    return tag.replace('data:' + mime + ';base64,' + b64, 'data:' + out.mime + ';base64,' + out.data.toString('base64'));
  });
}

/** Replace the biggest remaining pictures with placeholders until the notebook fits the budget. */
function applyBudget(pages, budget, stats) {
  const limit = budget || TOTAL_BUDGET;
  const found = [];
  let total = 0;
  pages.forEach((p, pi) => {
    let m;
    const re = new RegExp(IMG_RE.source, 'gi');
    while ((m = re.exec(p.html))) {
      const bytes = Math.floor(m[2].length * 3 / 4);
      total += bytes;
      found.push({ pi, tag: m[0], bytes });
    }
  });
  if (total <= limit) return 0;
  found.sort((a, b) => b.bytes - a.bytes);
  let removed = 0;
  for (const f of found) {
    if (total <= limit) break;
    pages[f.pi].html = pages[f.pi].html.replace(f.tag, PLACEHOLDER);
    total -= f.bytes;
    removed++;
  }
  if (stats) stats.omitted = (stats.omitted || 0) + removed;
  return removed;
}

module.exports = { shrinkHtml, applyBudget, TOTAL_BUDGET };
