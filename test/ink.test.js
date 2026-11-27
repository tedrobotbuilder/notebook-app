'use strict';
const assert = require('assert');
const zlib = require('zlib');
const { decodeSigned, renderStrokes, colorRefToRgb } = require('../src/main/ink');

// encode like MS-ISF: length*2, then each value as (|v|<<1)|sign, 7 bits per byte
const uint = (n) => { const out = []; do { let b = n % 128; n = Math.floor(n / 128); if (n) b |= 0x80; out.push(b); } while (n); return out; };
const enc = (vals) => Buffer.from([...uint(vals.length * 2), ...vals.flatMap((v) => uint(Math.abs(v) * 2 + (v < 0 ? 1 : 0)))]);
assert.deepStrictEqual(decodeSigned(enc([500, 12, 15, 300, -3, 2, 70000, -123456])), [500, 12, 15, 300, -3, 2, 70000, -123456]);
assert.throws(() => decodeSigned(Buffer.from([0x20])));

assert.deepStrictEqual(colorRefToRgb(0x0000ff), [255, 0, 0]);
assert.deepStrictEqual(colorRefToRgb(0xff0000), [0, 0, 255]);

const r = renderStrokes([{ pts: [[0, 0], [4000, 0], [4000, 3000]], width: 100, color: [0, 0, 255], alpha: 1 }, { pts: [], width: 5 }]);
assert(r && r.png.slice(0, 8).toString('hex') === '89504e470d0a1a0a');
// decode the PNG: size matches and the corner is transparent while the stroke is blue
const w = r.png.readUInt32BE(16); const h = r.png.readUInt32BE(20);
assert(w > 100 && h > 50 && w === r.w && h === r.h);
let idat = Buffer.alloc(0); let p = 8;
while (p < r.png.length) { const len = r.png.readUInt32BE(p); const type = r.png.toString('latin1', p + 4, p + 8); if (type === 'IDAT') idat = Buffer.concat([idat, r.png.slice(p + 8, p + 8 + len)]); p += 12 + len; }
const raw = zlib.inflateSync(idat);
const px = (x, y) => { const o = y * (w * 4 + 1) + 1 + x * 4; return [raw[o], raw[o + 1], raw[o + 2], raw[o + 3]]; };
assert.strictEqual(px(0, h - 1)[3], 0);
const mid = px(Math.round(w / 2), Math.round(h * 0.2 + 0)); // somewhere along the top stroke region
let blue = 0; for (let x = 0; x < w; x++) for (let y = 0; y < h; y++) { const q = px(x, y); if (q[3] > 250 && q[2] > 200 && q[0] < 30) blue++; }
assert(blue > 200, 'stroke pixels drawn: ' + blue + ' ' + mid);
assert.strictEqual(renderStrokes([]), null);
console.log('ink tests passed');
