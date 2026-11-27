'use strict';
// Exercises the HTML -> model -> .txt/.docx/.xlsx pipeline. Needs jsdom (dev only); skipped if absent.
const assert = require('assert');
const fs = require('fs');
const path = require('path');
let JSDOM;
try { ({ JSDOM } = require('jsdom')); } catch (_) { console.log('export tests skipped (jsdom not installed)'); process.exit(0); }
const dom = new JSDOM('');
global.window = dom.window; global.DOMParser = dom.window.DOMParser;
const Model = require('../src/renderer/export-model');
const { buildDocx, buildXlsx } = require('../src/main/exporters');

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const html = '<h2>Heading</h2><p>Plain <b>bold</b> <i>it</i> <u>und</u> <a href="https://example.com">link</a></p><p><br></p>' +
  '<ul><li>one<ul><li>nested</li></ul></li><li><input type="checkbox" checked> done</li></ul><ol><li>a</li><li>b</li></ol>' +
  '<table><tr><th>H1</th><th>H2</th></tr><tr><td style="background-color:#ffff00">x</td><td>y<br>z</td></tr></table>' +
  '<p><img src="data:image/png;base64,' + PNG + '"></p><hr><blockquote>quoted</blockquote><pre>code\n  line</pre>';
const model = Model.buildModel('NB', 'notebook', [{ name: 'Sec', pages: [{ title: 'P1', level: 0, html }, { title: 'P1 sub', level: 1, html: '<p>child</p>' }] }]);

const txt = Model.modelToText(model);
assert(/P1\n-+/.test(txt) && txt.includes('- one') && txt.includes('  - nested') && txt.includes('1. a') && txt.includes('☑ done'), txt);
assert(txt.includes('H1\tH2') && txt.includes('link (https://example.com)') && txt.includes('[image]'), txt);

(async () => {
  const d = await buildDocx(model);
  const x = await buildXlsx(model);
  assert(d.slice(0, 2).toString() === 'PK' && x.slice(0, 2).toString() === 'PK');
  const out = process.env.EXPORT_TEST_OUT;
  if (out) { fs.writeFileSync(path.join(out, 'test.docx'), d); fs.writeFileSync(path.join(out, 'test.xlsx'), x); fs.writeFileSync(path.join(out, 'test.txt'), txt); }
  // page mode
  const pm = Model.buildModel('Only', 'page', [{ name: '', pages: [{ title: 'Only', html }] }]);
  assert((await buildDocx(pm)).length > 1000 && (await buildXlsx(pm)).length > 1000);
  console.log('export tests passed');
})().catch((e) => { console.error(e); process.exit(1); });
