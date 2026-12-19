// Fixes from a twelfth review: an earlier xref offset a few bytes off is
// fixed up with the real object header that follows %%EOF (the first object
// of an update) or the file's header when other bytes come before %PDF.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

const CAT = '<< /Type /Catalog /Pages 2 0 R >>';
const pad = (n) => String(n).padStart(10, '0');
const read = (s) => readMetadata(new Uint8Array(Buffer.from(s, 'latin1')));
const info = (author) => [10, `<< /Author (${author}) >>`];
const rev = (...objects) => ({ objects, trailer: '/Root 1 0 R /Info 10 0 R' });

// Points the xref entry for the object whose header starts at `at` two bytes
// into that header.
function moveEntry(s, at) {
  const bad = s.replace(`${pad(at)} 00000 n`, `${pad(at + 2)} 00000 n`);
  assert.notEqual(bad, s);
  return bad;
}

describe('earlier PDF revisions, twelfth review', () => {
  test('a header straight after %%EOF counts', () => {
    const s = Buffer.from(makePdf([
      rev([1, CAT], ...pages(['a']), info('First')),
      rev(info('Old')),
      rev(info('New')),
    ])).toString('latin1');
    const at = s.indexOf('%%EOF\n10 0 obj\n<< /Author (Old)') + 6;
    assert.ok(at > 6);
    const m = read(moveEntry(s, at));
    assert.equal(m.info.Author, 'New');
    assert.deepEqual(m.older.map((o) => o.raw).sort(), ['First', 'Old']);
  });

  test('a header straight after %%EOF and a lone CR counts', () => {
    const s = Buffer.from(makePdf([
      rev([1, CAT], ...pages(['a']), info('First')),
      rev(info('Old')),
      rev(info('New')),
    ])).toString('latin1').replace('%%EOF\n10 0 obj\n<< /Author (Old)', '%%EOF\r10 0 obj\n<< /Author (Old)');
    const at = s.indexOf('%%EOF\r10 0 obj\n<< /Author (Old)') + 6;
    const m = read(moveEntry(s, at));
    assert.deepEqual(m.older.map((o) => o.raw).sort(), ['First', 'Old']);
  });

  test('a header after the file header counts when other bytes come before %PDF', () => {
    const junk = 'From: someone\r\n\r\n';
    const t = Buffer.from(makePdf([
      rev(info('Old'), [1, CAT], ...pages(['a'])),
      rev(info('New')),
    ])).toString('latin1');
    // Every offset moves by the bytes put in front.
    const s = junk + t
      .replace(/(\d{10})( \d{5} n)/g, (_, o, r) => pad(+o + junk.length) + r)
      .replace(/startxref\n(\d+)/g, (_, o) => `startxref\n${+o + junk.length}`)
      .replace(/\/Prev (\d+)/g, (_, o) => `/Prev ${+o + junk.length}`);
    const at = s.indexOf('10 0 obj\n<< /Author (Old)');
    assert.equal(read(s).older.map((o) => o.raw).join(), 'Old');
    const m = read(moveEntry(s, at));
    assert.equal(m.info.Author, 'New');
    assert.deepEqual(m.older.map((o) => o.raw), ['Old']);
  });

  test('a header on the %%EOF line still does not count', () => {
    const s = Buffer.from(makePdf([
      rev([1, CAT], ...pages(['a']), info('First')),
      rev(info('Old')),
      rev(info('New')),
    ])).toString('latin1').replace('%%EOF\n10 0 obj\n<< /Author (Old)', '%%EOF 10 0 obj\n<< /Author (Old)');
    const at = s.indexOf('%%EOF 10 0 obj\n<< /Author (Old)') + 6;
    const m = read(moveEntry(s, at));
    assert.deepEqual(m.older.map((o) => o.raw), ['First']);
  });
});
