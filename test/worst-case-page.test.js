// Worst-case values on the page. A PDF whose page tree claims
// 1000000000000000000000, -3 or 2.5 pages showed "1e+21 pages", "-3 pages"
// or "2.5 pages" next to its name. Custom properties named in Hebrew,
// Japanese or emoji of the same length, or "p q" and "p_q", got the same
// input id, so a label and the focus after a fix went to the wrong box. Long
// names and values with no spaces ran out of the message line, the saved
// line, the check's detail line, the read-back names and the Remove button.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

const withCount = (count) => makePdf([{
  objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['hi']).map(([n, b]) => [n, n === 2 ? b.replace('/Count 1', `/Count ${count}`) : b])],
  trailer: '/Root 1 0 R',
}]);

test('a page count that is not a whole number of pages is not shown', () => {
  assert.equal(readMetadata(withCount('1')).pageCount, 1);
  for (const c of ['1000000000000000000000', '-3', '2.5', '9'.repeat(60)]) {
    assert.equal(readMetadata(withCount(c)).pageCount, null, c);
  }
});

test('every custom property gets its own input id', () => {
  const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
  const start = src.indexOf('function inputId(');
  const inputId = new Function(`${src.slice(start, src.indexOf('\n}\n', start) + 2)}; return inputId;`)();
  const keys = ['Author', 'Creator', 'custom: 名前', 'custom: שם', 'custom: 😀', 'custom: p q', 'custom: p_q', 'custom: p-q',
    'custom: <b>', 'custom: x"y', 'Creator-help', 'Creator_help'];
  const ids = keys.map(inputId);
  assert.equal(new Set(ids).size, keys.length, ids.join(' '));
  for (const id of ids) assert.match(id, /^f-[A-Za-z0-9_]+$/);
  // The help, zone and label ids add a suffix starting with "-", which no
  // other key's id can end in.
  assert.ok(!ids.includes(`${inputId('Creator')}-help`));
});

test('long names and values wrap wherever the page shows them', () => {
  const css = readFileSync(new URL('../style.css', import.meta.url), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');
  const rules = [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)].map((m) => ({ sel: m[1].split(',').map((s) => s.trim()), body: m[2] }));
  for (const sel of ['.message', '.result-sub', '.verify-detail', '.readback dt', '.field-actions']) {
    assert.ok(rules.some((r) => r.sel.includes(sel) && /overflow-wrap:\s*anywhere/.test(r.body)), sel);
  }
});
