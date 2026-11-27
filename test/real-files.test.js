'use strict';
// Tests the structured .one parser against real OneNote files.
// Set ONENOTE_SAMPLES to a folder containing real .one samples (e.g. the onenote.rs test samples).
// Without it these tests are skipped.
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const { parseSectionBuffer } = require('../src/main/onenote-parser');

const dir = process.env.ONENOTE_SAMPLES;
if (!dir || !fs.existsSync(dir)) { console.log('real-files tests skipped (set ONENOTE_SAMPLES)'); process.exit(0); }
const load = (rel) => parseSectionBuffer(fs.readFileSync(path.join(dir, rel)));
const summary = (r) => r.pages.map((p) => p.level + ':' + p.title);

assert.deepStrictEqual(summary(load('joplin/Notebook with subsections and subpages/Section 1.one')), [
  '0:Page 1', '1:Page 1-a', '1:Page 1-b', '0:Page 2', '1:Page 2-a', '2:Page 2-a-a', '2:Page 2-a-b', '1:Page 2-b', '2:Page 2-b-a']);
assert.deepStrictEqual(summary(load('joplin/onenote_desktop.one')), ['0:Test', '0:Another page', '0:Page 3']);
assert.strictEqual(load('joplin/checkboxes_and_unicode.one').pages.length, 4);
// handwriting is drawn as pictures (one drawing per run of ink objects)
const hw = load('handwriting_recognition.one');
assert(/alt="Ink drawing"/.test(hw.pages[0].html) && !hw.warnings.some((w) => /ink/i.test(w)));
console.log('real-file parser tests passed');
