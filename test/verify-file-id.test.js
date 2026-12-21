// The writer gives each saved PDF a fresh random file ID in its trailer.
// A short old value ("123", or its hex 313233) can turn up in that random
// hex by chance; verify must not call it still in the file. A real
// leftover anywhere else is still found.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { openFile } from '../src/ui-formats.js';
import { checkGone, pdfIdRanges } from '../src/verify.js';
import { makePdf, pages } from './helpers.js';

const b = (s) => Buffer.from(s, 'latin1');
const latin1 = (x) => Buffer.from(x).toString('latin1');

// Random bytes whose hex reads 123A313233...: both "123" and the hex of "123".
const rigged = (t) => t.mock.method(globalThis.crypto, 'getRandomValues', (a) => {
  for (let i = 0; i < a.length; i++) a[i] = [0x12, 0x3a, 0x31, 0x32, 0x33][i % 5];
  return a;
});

async function saved(t, objects) {
  rigged(t);
  const bytes = makePdf([{ objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Kept 11 0 R >>'], ...pages(['hi']), ...objects], trailer: '/Root 1 0 R /Info 10 0 R' }]);
  const doc = await openFile('a.pdf', bytes);
  return doc.write({ info: { Author: null }, write: { xmpIds: 'none' } });
}

test('an old value that only shows up in the new random trailer ID is gone', async (t) => {
  const out = await saved(t, [[10, '<< /Author (123) /Title (Report) >>'], [11, '<< /Note (x) >>']]);
  const s = latin1(out);
  const id = s.slice(s.lastIndexOf('trailer'));
  assert.match(id, /\/ID \[<123A313233[0-9A-F]*> <123A313233[0-9A-F]*>\]/);
  assert.deepEqual(checkGone(out, ['123']), [{ value: '123', found: [] }]);
});

test('the same value kept elsewhere in the saved file is still found', async (t) => {
  const out = await saved(t, [[10, '<< /Author (123) >>'], [11, '<< /Note (123) >>']]);
  assert.deepEqual(checkGone(out, ['123'])[0].found, ['123']);
});

test('only the hex of the trailer and xref stream /ID is left out', () => {
  const tail = 'trailer\n<< /Size 3 /ID [<313233AB> <313233AB>] >>\nstartxref\n9\n%%EOF\n';
  assert.deepEqual(checkGone(b(`%PDF-1.4\n${tail}`), ['123'])[0].found, []);
  // Quartz's layout: spaces inside the array and a line break between.
  assert.deepEqual(checkGone(b('%PDF-1.4\ntrailer\n<< /ID [ <a0313233>\n<a0313233> ] >>\nstartxref\n9\n'), ['123'])[0].found, []);
  const xs = '5 0 obj\n<< /Type /XRef /Size 6 /ID [<313233> <313233>] /W [1 2 1] /Length 0 >>\nstream\n\nendstream\nendobj\n';
  assert.deepEqual(checkGone(b(`%PDF-1.5\n${xs}startxref\n9\n`), ['123'])[0].found, []);
  // The same hex outside a trailer or xref stream is searched.
  assert.deepEqual(checkGone(b(`%PDF-1.4\n4 0 obj\n<< /ID [<313233> <313233>] >>\nendobj\n${tail}`), ['123'])[0].found, ['313233']);
  // So is the rest of the trailer.
  assert.deepEqual(checkGone(b('%PDF-1.4\ntrailer\n<< /Note (123) /ID [<AB> <AB>] >>\nstartxref\n9\n'), ['123'])[0].found, ['123']);
  assert.equal(pdfIdRanges('trailer\n<< /ID [<AB> <CD>] >>\nstartxref').length, 2);
});

test('a file of many trailers or xref streams is searched in linear time', () => {
  for (const s of ['trailer <<'.repeat(200000), '1 0 obj << /Type /XRef '.repeat(100000), 'trailer << /ID [<AB> <AB>] >> startxref '.repeat(50000)]) {
    const t = performance.now();
    checkGone(b(s), ['123']);
    assert.ok(performance.now() - t < 2000, `${s.slice(0, 20)}...: ${Math.round(performance.now() - t)} ms`);
  }
});
