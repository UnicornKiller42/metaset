// Fixes from a sixth review: earlier PDF revisions' Info values.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

const older = (m) => m.older.map((o) => [o.key, o.raw, o.revision]);
const CAT = '<< /Type /Catalog /Pages 2 0 R /Lang (Hidden Lang) >>';

describe('earlier PDF revisions, sixth review', () => {
  test('a string an update replaced on its own, under the same Info dictionary, is an older value', () => {
    // Info 10 points at string 15; the update writes 15 alone. Read through
    // the current objects, the old Info said New Name too and Old Name was hidden.
    const m = readMetadata(makePdf([
      { objects: [[1, CAT], ...pages(['a']), [10, '<< /Author 15 0 R >>'], [15, '(Old Name)']], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[15, '(New Name)']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ]));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Old Name', 1]]);
  });

  test("an earlier Info dictionary's references are followed as that revision held them", () => {
    // The update moves Info to 11 and reuses 15 for something else: the old
    // Author is Old Name, not what 15 holds now.
    const m = readMetadata(makePdf([
      { objects: [[1, CAT], ...pages(['a']), [10, '<< /Author 15 0 R >>'], [15, '(Old Name)']], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[11, '<< /Author (New Name) >>'], [15, '(Not An Author)']], trailer: '/Root 1 0 R /Info 11 0 R' },
    ]));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Old Name', 1]]);
  });

  test('an earlier xref entry that points at another object reads nothing for it', () => {
    // The first revision's table lists Info 10 at the catalog's offset: the
    // catalog's keys were listed as older Info values.
    const s = Buffer.from(makePdf([
      { objects: [[1, CAT], ...pages(['a']), [10, '<< /Author (Old Name) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[10, '<< /Author (New Name) >>']], trailer: '/Root 1 0 R /Info 10 0 R' },
    ])).toString('latin1');
    const pad = (n) => String(n).padStart(10, '0');
    const at = s.indexOf(`10 1\n${pad(s.indexOf('\n10 0 obj') + 1)}`);
    assert.ok(at > 0);
    const bad = s.slice(0, at) + s.slice(at).replace(/^10 1\n\d{10}/, `10 1\n${pad(s.indexOf('1 0 obj'))}`);
    const m = readMetadata(new Uint8Array(Buffer.from(bad, 'latin1')));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), []);
  });

  test('a large Info dictionary that a thousand updates share is read once', () => {
    // Each update read all its values again: a few MB of file took a minute.
    const keys = Array.from({ length: 40000 }, (_, k) => `/K${k} (v${k})`).join(' ');
    const revs = [{ objects: [[1, CAT], ...pages(['a']), [10, `<< ${keys} >>`]], trailer: '/Root 1 0 R /Info 10 0 R' }];
    for (let i = 0; i < 999; i++) revs.push({ objects: [[90, '<< >>']], trailer: '/Root 1 0 R /Info 10 0 R' });
    const bytes = makePdf(revs);
    const t = Date.now();
    const m = readMetadata(bytes);
    assert.deepEqual(m.older, []);
    assert.ok(Date.now() - t < 4000, `took ${Date.now() - t} ms`);
  });
});
