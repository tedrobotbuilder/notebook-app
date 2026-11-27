'use strict';
/*
 * Ink support: decodes OneNote ink strokes and draws them into a PNG (pure JavaScript, no native modules,
 * so it also works inside the import worker thread).
 *
 * Units: ink coordinates are 0.01 mm. At 96 DPI one unit is 0.0378 CSS pixels.
 */
const zlib = require('zlib');

const UNIT_TO_PX = 96 / 2540;       // CSS pixels per ink unit
const MAX_SIDE = 2400;              // longest side of the produced bitmap
const MAX_PIXELS = 5000000;         // total pixel cap for one bitmap

// ---- [MS-ISF] multi-byte signed integers ----
function decodeSigned(buf) {
  const vals = [];
  let p = 0;
  const readUint = () => {
    let v = 0;
    let mul = 1;
    for (let n = 0; n < 10; n++) {
      if (p >= buf.length) throw new Error('ink data truncated');
      const b = buf[p++];
      v += (b & 0x7f) * mul;
      mul *= 128;
      if (!(b & 0x80)) return v;
    }
    throw new Error('ink integer too long');
  };
  const count = Math.floor(readUint() / 2);
  if (count > buf.length) throw new Error('ink data length is implausible');
  for (let i = 0; i < count; i++) {
    const v = readUint();
    const mag = Math.floor(v / 2);
    vals.push(v % 2 === 1 ? -mag : mag);
  }
  return vals;
}

const GUID_X = '8f6a8a59c052a04b93afaf357411a561';
const GUID_Y = '759f3fb5e0049844a7eec30dbb5a9011';

/** Reads the dimension list of a stroke-properties object (32 bytes each: GUID, lower, upper). */
function dimensionIndexes(dimBuf) {
  let ix = -1;
  let iy = -1;
  let n = 0;
  if (dimBuf) {
    n = Math.floor(dimBuf.length / 32);
    for (let i = 0; i < n; i++) {
      const g = dimBuf.subarray(i * 32, i * 32 + 16).toString('hex');
      if (g === GUID_X) ix = i; else if (g === GUID_Y) iy = i;
    }
  }
  return { n, ix, iy };
}

/** Turns the delta-coded, dimension-first ink path into absolute [x, y] points. */
function strokePoints(pathBuf, dims, scaleX, scaleY) {
  if (!pathBuf || dims.ix < 0 || dims.iy < 0 || !dims.n) return [];
  const data = decodeSigned(pathBuf);
  const per = Math.floor(data.length / dims.n);
  if (per < 1) return [];
  const pts = [];
  let x = 0;
  let y = 0;
  for (let i = 0; i < per; i++) {
    x += data[dims.ix * per + i];
    y += data[dims.iy * per + i];
    pts.push([x * scaleX, y * scaleY]);
  }
  return pts;
}

// ---- PNG encoding ----
let crcTable = null;
function crc32(buf) {
  if (typeof zlib.crc32 === 'function') return zlib.crc32(buf) >>> 0;
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; crcTable[n] = c >>> 0; }
  }
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}
function pngChunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type, 'latin1'), data]);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
}
function encodePng(rgba, w, h) {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 6;
  const stride = w * 4;
  const raw = Buffer.alloc((stride + 1) * h);
  for (let y = 0; y < h; y++) { raw[y * (stride + 1)] = 0; rgba.copy(raw, y * (stride + 1) + 1, y * stride, y * stride + stride); }
  return Buffer.concat([Buffer.from('89504e470d0a1a0a', 'hex'), pngChunk('IHDR', ihdr), pngChunk('IDAT', zlib.deflateSync(raw, { level: 6 })), pngChunk('IEND', Buffer.alloc(0))]);
}

/** COLORREF (0x00BBGGRR) -> [r, g, b] */
function colorRefToRgb(v) {
  if (v === null || v === undefined || Number.isNaN(v)) return [0, 0, 0];
  const n = v >>> 0;
  return [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff];
}

/**
 * strokes: [{ pts:[[x,y]...] (ink units, absolute), width (ink units), color:[r,g,b], alpha (0..1) }]
 * Returns { png, cssW, cssH } or null when there is nothing to draw.
 */
function renderStrokes(strokes) {
  strokes = strokes.filter((s) => s.pts && s.pts.length);
  if (!strokes.length) return null;
  let minX = Infinity; let minY = Infinity; let maxX = -Infinity; let maxY = -Infinity;
  for (const s of strokes) {
    const r = Math.max(s.width || 30, 10) / 2;
    for (const [x, y] of s.pts) {
      if (x - r < minX) minX = x - r; if (y - r < minY) minY = y - r;
      if (x + r > maxX) maxX = x + r; if (y + r > maxY) maxY = y + r;
    }
  }
  const pad = 40;
  minX -= pad; minY -= pad; maxX += pad; maxY += pad;
  const cssW = Math.max(1, (maxX - minX) * UNIT_TO_PX);
  const cssH = Math.max(1, (maxY - minY) * UNIT_TO_PX);
  // draw at 1.5x the CSS size for crisp lines, within the size caps
  let k = 1.5 * UNIT_TO_PX;
  k = Math.min(k, MAX_SIDE / Math.max(maxX - minX, maxY - minY), Math.sqrt(MAX_PIXELS / ((maxX - minX) * (maxY - minY))));
  const W = Math.max(1, Math.ceil((maxX - minX) * k));
  const H = Math.max(1, Math.ceil((maxY - minY) * k));
  const rgba = Buffer.alloc(W * H * 4); // straight-alpha accumulation done in float rows below
  const accA = new Float32Array(W * H);
  const accR = new Float32Array(W * H);
  const accG = new Float32Array(W * H);
  const accB = new Float32Array(W * H);

  for (const s of strokes) {
    const r = Math.max(1.0, (Math.max(s.width || 30, 10) * k) / 2);
    const P = s.pts.map(([x, y]) => [(x - minX) * k, (y - minY) * k]);
    let bx0 = Infinity; let by0 = Infinity; let bx1 = -Infinity; let by1 = -Infinity;
    for (const [x, y] of P) { if (x < bx0) bx0 = x; if (y < by0) by0 = y; if (x > bx1) bx1 = x; if (y > by1) by1 = y; }
    bx0 = Math.max(0, Math.floor(bx0 - r - 1)); by0 = Math.max(0, Math.floor(by0 - r - 1));
    bx1 = Math.min(W - 1, Math.ceil(bx1 + r + 1)); by1 = Math.min(H - 1, Math.ceil(by1 + r + 1));
    const bw = bx1 - bx0 + 1;
    const bh = by1 - by0 + 1;
    if (bw <= 0 || bh <= 0) continue;
    const cov = new Float32Array(bw * bh);
    const seg = (ax, ay, bx, by) => {
      const x0 = Math.max(bx0, Math.floor(Math.min(ax, bx) - r - 1));
      const x1 = Math.min(bx1, Math.ceil(Math.max(ax, bx) + r + 1));
      const y0 = Math.max(by0, Math.floor(Math.min(ay, by) - r - 1));
      const y1 = Math.min(by1, Math.ceil(Math.max(ay, by) + r + 1));
      const dx = bx - ax; const dy = by - ay;
      const l2 = dx * dx + dy * dy;
      for (let y = y0; y <= y1; y++) {
        for (let x = x0; x <= x1; x++) {
          const px = x + 0.5; const py = y + 0.5;
          let t = l2 ? ((px - ax) * dx + (py - ay) * dy) / l2 : 0;
          t = t < 0 ? 0 : t > 1 ? 1 : t;
          const ex = px - (ax + t * dx); const ey = py - (ay + t * dy);
          const d = Math.sqrt(ex * ex + ey * ey);
          const c = r + 0.5 - d;
          if (c <= 0) continue;
          const cc = c > 1 ? 1 : c;
          const i = (y - by0) * bw + (x - bx0);
          if (cc > cov[i]) cov[i] = cc;
        }
      }
    };
    if (P.length === 1) seg(P[0][0], P[0][1], P[0][0], P[0][1]);
    for (let i = 1; i < P.length; i++) seg(P[i - 1][0], P[i - 1][1], P[i][0], P[i][1]);
    const a0 = s.alpha === undefined ? 1 : s.alpha;
    const [cr, cg, cb] = s.color || [0, 0, 0];
    for (let y = 0; y < bh; y++) {
      for (let x = 0; x < bw; x++) {
        const c = cov[y * bw + x];
        if (!c) continue;
        const a = c * a0;
        const j = (y + by0) * W + (x + bx0);
        // "over" compositing in premultiplied form
        const inv = 1 - a;
        accR[j] = cr * a + accR[j] * inv;
        accG[j] = cg * a + accG[j] * inv;
        accB[j] = cb * a + accB[j] * inv;
        accA[j] = a + accA[j] * inv;
      }
    }
  }
  for (let j = 0; j < W * H; j++) {
    const a = accA[j];
    if (a <= 0) continue;
    rgba[j * 4] = Math.min(255, Math.round(accR[j] / a));
    rgba[j * 4 + 1] = Math.min(255, Math.round(accG[j] / a));
    rgba[j * 4 + 2] = Math.min(255, Math.round(accB[j] / a));
    rgba[j * 4 + 3] = Math.min(255, Math.round(a * 255));
  }
  return { png: encodePng(rgba, W, H), cssW: Math.round(cssW), cssH: Math.round(cssH), w: W, h: H };
}

module.exports = { decodeSigned, dimensionIndexes, strokePoints, renderStrokes, colorRefToRgb, encodePng, UNIT_TO_PX };
