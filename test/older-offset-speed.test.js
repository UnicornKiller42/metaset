// An earlier xref offset a few bytes off is fixed up by looking for the
// object's header nearby. That look built and compiled a new pattern for
// each object number, about 150 us each: 10,000 such Info values took
// about 2 s, and the 100,000 olderInfo allows about 20 s.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

const CAT = '<< /Type /Catalog /Pages 2 0 R >>';
const pad = (n) => String(n).padStart(10, '0');

// An earlier Info dictionary with k values, each in its own object (`first`
// on, at least 1000), whose xref entries point `shift` bytes away from the header.
function offsetsOff(k, shift, first = 1000) {
  const vals = Array.from({ length: k }, (_, i) => [first + i, `(Old ${i})`]);
  const info = `<< ${vals.map(([n], i) => `/K${i} ${n} 0 R`).join(' ')} >>`;
  const s = Buffer.from(makePdf([
    { objects: [[1, CAT], ...pages(['a']), [10, info], ...vals], trailer: '/Root 1 0 R /Info 10 0 R' },
    { objects: [[10, '<< /Author (New) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
  ])).toString('latin1');
  const bad = s.replace(/^(\d+) 1\n(\d{10}) 00000 n/gm, (line, n, off) => (+n >= 1000 ? `${n} 1\n${pad(+off + shift)} 00000 n` : line));
  return new Uint8Array(Buffer.from(bad, 'latin1'));
}

const older = (bytes) => readMetadata(bytes).older.map((o) => [o.key, o.raw, o.revision]);

describe('earlier xref offsets a few bytes off', () => {
  test('still give the right older values, in order', () => {
    const want = [0, 1, 2].map((i) => [`K${i}`, `Old ${i}`, 1]);
    assert.deepEqual(older(offsetsOff(3, 0)), want);
    for (const shift of [-3, -1, 1, 2, 5, 30]) assert.deepEqual(older(offsetsOff(3, shift)), want, `off by ${shift}`);
  });

  test('10,000 of them cost little more than exact offsets', () => {
    const K = 10000;
    const exact = offsetsOff(K, 0);
    const off = offsetsOff(K, 2);
    const time = (bytes) => {
      const t = performance.now();
      const m = readMetadata(bytes);
      return [performance.now() - t, m];
    };
    // A warm-up read first: the first read compiles the reader, which made the
    // exact run look slower and hid part of the difference.
    assert.equal(time(exact)[1].older.length, K);
    // The quicker of up to three rounds, so one busy moment on the machine is
    // not taken for the cost. Each later round uses new object numbers: the
    // engine keeps compiled patterns, so the same numbers again cost nothing
    // even before the fix.
    let base = Infinity;
    let took = Infinity;
    for (let round = 0; round < 3 && !(took - base < 300); round++) {
      base = Math.min(base, time(exact)[0]);
      const [ms, m] = time(round ? offsetsOff(K, 2, 1000 + round * K) : off);
      took = Math.min(took, ms);
      assert.equal(m.older.length, K);
      assert.equal(m.older.at(-1).raw, `Old ${K - 1}`);
    }
    // About 1.7 s more before the fix, under 0.1 s after.
    assert.ok(took - base < 300, `took ${Math.round(took)} ms, ${Math.round(base)} ms with exact offsets`);
  });
});
