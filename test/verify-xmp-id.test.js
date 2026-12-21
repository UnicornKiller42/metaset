// The writer gives the new XMP fresh random IDs (xmpMM:DocumentID and
// InstanceID, uuid:...). A short old value ("123", or its hex 313233) can
// turn up in them by chance; verify must not call it still in the file.
// A real leftover elsewhere, and an old ID the file keeps, are still found.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { openFile } from '../src/ui-formats.js';
import { deflateSync } from 'node:zlib';
import { checkGone, markFresh } from '../src/verify.js';
import { makePdf, pages } from './helpers.js';

const latin1 = (x) => Buffer.from(x).toString('latin1');

// Random bytes whose hex reads 123a313233...: both "123" and the hex of "123".
const rigged = (t) => t.mock.method(globalThis.crypto, 'getRandomValues', (a) => {
  for (let i = 0; i < a.length; i++) a[i] = [0x12, 0x3a, 0x31, 0x32, 0x33][i % 5];
  return a;
});

async function saved(t, objects, write = {}) {
  rigged(t);
  const bytes = makePdf([{ objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Kept 11 0 R >>'], ...pages(['hi']), ...objects], trailer: '/Root 1 0 R /Info 10 0 R' }]);
  const doc = await openFile('a.pdf', bytes);
  return doc.write({ info: { Author: null }, write: { trailerId: false, ...write } });
}

for (const xmpIds of ['random', 'word']) {
  test(`an old value that only shows up in the new XMP IDs is gone (${xmpIds})`, async (t) => {
    const out = await saved(t, [[10, '<< /Author (123) /Title (Report) >>'], [11, '<< /Note (x) >>']], { xmpIds });
    const s = latin1(out);
    assert.match(s, /xmpMM:DocumentID>uuid:123a3132/i);
    assert.match(s, /xmpMM:InstanceID>uuid:123a3132/i);
    assert.deepEqual(checkGone(out, ['123', '313233']), [{ value: '123', found: [] }, { value: '313233', found: [] }]);
  });
}

test('the same value kept elsewhere in the saved file is still found', async (t) => {
  const out = await saved(t, [[10, '<< /Author (123) /Title (Report) >>'], [11, '<< /Note (123) >>']]);
  assert.match(latin1(out), /xmpMM:DocumentID>uuid:123a3132/);
  assert.deepEqual(checkGone(out, ['123'])[0].found, ['123']);
});

test('an old ID kept in the file is still found', async (t) => {
  const old = 'uuid:5c1f0b9e-3312-4a31-b233-123a31323312';
  const out = await saved(t, [[10, '<< /Author (123) /Title (Report) >>'], [11, `<< /Note (${old}) >>`]]);
  assert.deepEqual(checkGone(out, [old])[0].found, [old]);
});

test('a fresh ID inside a compressed stream is left out too, the rest of the stream is not', () => {
  const id = 'uuid:123a3132-3312-4a31-b233-123a31323312';
  const xmp = (note) => deflateSync(Buffer.from(`<xmpMM:DocumentID>${id}</xmpMM:DocumentID>${note}`));
  for (const [note, found] of [['', []], ['<x>123</x>', ['123']]]) {
    const z = xmp(note);
    const out = new Uint8Array(Buffer.concat([Buffer.from(`%PDF-1.5\n1 0 obj\n<< /Length ${z.length} /Filter /FlateDecode >>\nstream\n`), z, Buffer.from('\nendstream\nendobj\n')]));
    assert.ok(checkGone(out, ['123'])[0].found.length > 0);
    markFresh(out, [id]);
    assert.deepEqual(checkGone(out, ['123'])[0].found, found);
  }
});
