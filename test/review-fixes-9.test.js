// Fixes from an eighth review: an earlier xref offset a few bytes off is
// fixed up only with a real object header, not the same text inside a
// string or a stream's data.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages, stream } from './helpers.js';

const older = (m) => m.older.map((o) => [o.key, o.raw, o.revision]);
const CAT = '<< /Type /Catalog /Pages 2 0 R >>';
const pad = (n) => String(n).padStart(10, '0');
const read = (s) => readMetadata(new Uint8Array(Buffer.from(s, 'latin1')));

describe('earlier PDF revisions, eighth review', () => {
  test('an off offset is not fixed up with "10 0 obj" inside a string', () => {
    // The offset lands on the "(" of a string in object 9 that reads like a
    // header: that text was taken for object 10, ahead of the real one 42
    // bytes on.
    const s = Buffer.from(makePdf([
      { objects: [[1, CAT], ...pages(['a']), [9, '<< /Subject (10 0 obj << /Author (Fake) >>) >>'], [10, '<< /Author (Old Name) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /Author (New Name) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ])).toString('latin1');
    const at = s.indexOf('\n10 0 obj\n') + 1;
    const bad = s.replace(`10 1\n${pad(at)}`, `10 1\n${pad(s.indexOf('(10 0 obj'))}`);
    assert.notEqual(bad, s);
    const m = read(bad);
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Old Name', 1]]);
  });

  test('an off offset is not fixed up with "10 0 obj" inside stream data', () => {
    // The offset is object 11's, a stream whose data starts with a line that
    // reads like a header: that line was taken for object 10.
    const s = Buffer.from(makePdf([
      { objects: [[1, CAT], ...pages(['a']), [10, '<< /Author (Old) >>'], [11, stream('', '10 0 obj << /Author (Fake) >>')]], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /Author (New) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ])).toString('latin1');
    const at = s.indexOf('\n10 0 obj\n') + 1;
    const bad = s.replace(`10 1\n${pad(at)}`, `10 1\n${pad(s.indexOf('\n11 0 obj\n') + 1)}`);
    assert.notEqual(bad, s);
    const m = read(bad);
    assert.equal(m.info.Author, 'New');
    assert.deepEqual(older(m), [['Author', 'Old', 1]]);
  });
});
