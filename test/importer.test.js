'use strict';
// Tests the .one importer against a SYNTHETIC file (header GUID + random filler + planted
// length-prefixed strings and images). It does not prove fidelity on real OneNote files.
const assert = require('assert');
const { importOneBuffer } = require('../src/main/onestore');

// deterministic filler so false-positive counts are reproducible
let seed = 12345;
const rnd = () => { seed = (seed * 1664525 + 1013904223) >>> 0; return seed & 0xff; };
const filler = (n) => Buffer.from(Array.from({ length: n }, rnd));

const u16 = (s) => { const b = Buffer.from(s, 'utf16le'); const h = Buffer.alloc(4); h.writeUInt32LE(b.length); return Buffer.concat([h, b]); };
const ascii = (s) => { const b = Buffer.from(s, 'latin1'); const h = Buffer.alloc(4); h.writeUInt32LE(b.length); return Buffer.concat([h, b]); };

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64');
// minimal JPEG-shaped byte stream: SOI, APP0, SOS + scan data (with FF00 stuffing), EOI
const JPG = Buffer.concat([
  Buffer.from('FFD8', 'hex'),
  Buffer.from('FFE000104A46494600010100000100010000', 'hex'), // APP0 'JFIF', length 16
  Buffer.from('FFDA000C03010002110311003F00', 'hex'),
  Buffer.from('1122FF00334455'.repeat(20), 'hex'),
  Buffer.from('FFD9', 'hex'),
]);

const header = Buffer.alloc(1024);
Buffer.from('E4525C7B8CD8A74DAEB15378D02996D3', 'hex').copy(header, 0);

const body = Buffer.concat([
  filler(50000), u16('Hello from page one'),
  filler(3001), // odd offset
  u16('Second paragraph with café and 12 apples'),
  filler(8000), ascii('Plain ASCII note about the project'),
  filler(777), u16('Calibri'), // noise: font name
  filler(100), u16('{7B5C52E4-D88C-4DA7-AEB1-5378D02996D3}'), // noise: GUID
  filler(100), u16('Hello from page one'), // duplicate
  filler(100), u16('日本語のメモです'),
  filler(100), u16('Line one\u000bLine two'),
  filler(20000), PNG, filler(5000), JPG, filler(50000),
]);

const good = importOneBuffer(Buffer.concat([header, body]), 'test.one');
const html = good.pages[0].html;
const texts = (html.match(/<p>(?!<img)(.*?)<\/p>/g) || []).map((s) => s.replace(/<\/?p>/g, ''));

assert.ok(html.includes('Hello from page one'), 'recovers UTF-16 text');
assert.ok(html.includes('café and 12 apples'), 'recovers accented text');
assert.ok(html.includes('Plain ASCII note about the project'), 'recovers ASCII text');
assert.ok(html.includes('日本語のメモです'), 'recovers CJK text');
assert.ok(html.includes('Line one<br>Line two'), 'normalises line breaks');
assert.strictEqual((html.match(/Hello from page one/g) || []).length, 1, 'deduplicates');
assert.ok(!/Calibri/.test(html), 'drops font-name noise');
assert.ok(!/7B5C52E4/.test(html), 'drops GUID noise');
assert.strictEqual(good.stats.images, 2, 'recovers PNG + JPEG');
assert.strictEqual(good.warnings.length, 0, 'no warnings for valid header');

// 1 note banner + 5 planted strings; allow a few random-filler false positives
const junk = texts.length - 1 - 5;
console.log('recovered paragraphs (incl. banner):', texts.length, '| false positives from 140 KB random filler:', Math.max(0, junk));
assert.ok(junk <= 3, 'few false positives in random data (got ' + junk + ')');

const bad = importOneBuffer(Buffer.concat([filler(1024), body]), 'other.one');
assert.ok(bad.warnings.length >= 1, 'warns on unrecognised header');
assert.throws(() => importOneBuffer(Buffer.alloc(10), 'tiny.one'), /too small/);

console.log('importer tests passed');
