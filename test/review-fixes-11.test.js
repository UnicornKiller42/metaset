// Fixes from an eleventh review: an earlier xref offset a few bytes off is
// fixed up with a real object header after endobj written straight after a
// delimiter, a comment after endobj or indented, a long comment line, more
// than 256 bytes of white space, or endstream with no EOL and no endobj.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages, stream } from './helpers.js';

const CAT = '<< /Type /Catalog /Pages 2 0 R >>';
const pad = (n) => String(n).padStart(10, '0');
const read = (s) => readMetadata(new Uint8Array(Buffer.from(s, 'latin1')));

// Replaces del bytes at pos with ins, moving the xref offsets, startxref and
// /Prev values after them.
function splice(s, pos, del, ins) {
  const fix = (n) => (n >= pos + del ? n + ins.length - del : n);
  return (s.slice(0, pos) + ins + s.slice(pos + del))
    .replace(/(\d{10})( \d{5} n)/g, (_, o, r) => pad(fix(+o)) + r)
    .replace(/startxref\n(\d+)/g, (_, o) => `startxref\n${fix(+o)}`)
    .replace(/\/Prev (\d+)/g, (_, o) => `/Prev ${fix(+o)}`);
}

// Object 10 holds the old Author after object 9, and an update replaces it.
const base = (o9 = '<< /A 1 >>') => Buffer.from(makePdf([
  { objects: [[1, CAT], ...pages(['a']), [9, o9], [10, '<< /Author (Old) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
  { objects: [[10, '<< /Author (New) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
])).toString('latin1');

// Object 10's first entry points two bytes into its header; the old Author
// is found only if the header there counts.
function check(s) {
  const at = s.indexOf('\n10 0 obj\n') + 1;
  const bad = s.replace(`10 1\n${pad(at)}`, `10 1\n${pad(at + 2)}`);
  assert.notEqual(bad, s);
  const m = read(bad);
  assert.equal(m.info.Author, 'New');
  assert.deepEqual(m.older.map((o) => [o.key, o.raw]), [['Author', 'Old']]);
}

const before10 = (s) => s.indexOf('\n10 0 obj\n');

describe('earlier PDF revisions, eleventh review', () => {
  test('a header after ">>endobj" counts', () => {
    const s = base();
    check(splice(s, s.indexOf('\nendobj\n10 0 obj'), 1, ''));
  });

  test('a header after a comment on the endobj line counts', () => {
    const s = base();
    check(splice(s, s.indexOf('\nendobj\n10 0 obj') + 7, 0, ' % object 9'));
  });

  test('a header after an indented comment line counts', () => {
    const s = base();
    check(splice(s, before10(s), 0, '\n  % object 10'));
  });

  test('a header after a comment line longer than 256 bytes counts', () => {
    const s = base();
    check(splice(s, before10(s), 0, `\n%${'x'.repeat(300)}`));
  });

  test('a header after more than 256 bytes of NULs or blank lines counts', () => {
    const s = base();
    check(splice(s, before10(s), 0, '\0'.repeat(300)));
    check(splice(s, before10(s), 0, '\r\n'.repeat(150)));
  });

  test('a header after endstream with no EOL before it and no endobj counts', () => {
    const s = base(stream('', 'abc'));
    check(splice(s, s.indexOf('\nendstream\nendobj\n10 0 obj'), 18, 'endstream\n'));
  });

  test('a header inside a comment still does not count', () => {
    // The offset is one byte into "10 0 obj" on a comment line; object
    // 10's real header is too far off.
    const s = base();
    const t = splice(s, before10(s), 0, `\n% 10 0 obj << /Author (Fake) >>${' '.repeat(80)}`);
    const at = t.indexOf('\n10 0 obj\n') + 1;
    const bad = t.replace(`10 1\n${pad(at)}`, `10 1\n${pad(t.indexOf('10 0 obj << /Author (Fake)') + 1)}`);
    assert.notEqual(bad, t);
    const m = read(bad);
    assert.equal(m.info.Author, 'New');
    assert.deepEqual(m.older, []);
  });
});
