'use strict';
const assert = require('assert');
const { shrinkHtml, applyBudget } = require('../src/main/imagebudget');
const mk = (n) => '<p><img src="data:image/png;base64,' + Buffer.alloc(n, 7).toString('base64') + '" style="width:50%"></p>';

// shrinking: resizer returning smaller data replaces the picture; small pictures are untouched
const stats = { shrunk: 0, savedBytes: 0 };
const big = mk(2 * 1024 * 1024);
const out = shrinkHtml(big + mk(1000), () => ({ mime: 'image/jpeg', data: Buffer.alloc(1000, 1) }), stats);
assert.strictEqual(stats.shrunk, 1);
assert(out.includes('data:image/jpeg;base64,') && out.includes('style="width:50%"'));
assert.strictEqual(shrinkHtml(big, null), big);
assert.strictEqual(shrinkHtml(big, () => null, {}), big);

// budget: biggest pictures are replaced first until the total fits
const pages = [{ html: mk(3000) + mk(500) }, { html: mk(2000) }];
const removed = applyBudget(pages, 3000, {});
assert.strictEqual(removed, 1);
assert(pages[0].html.includes('Picture omitted') && pages[0].html.includes('base64') && pages[1].html.includes('base64'));
assert.strictEqual(applyBudget([{ html: mk(100) }], 3000, {}), 0);
console.log('imagebudget tests passed');
