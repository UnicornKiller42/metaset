// A PDF name is a run of bytes, which PDF 1.7 says to read as UTF-8, and
// LibreOffice writes a user-defined property named Prüfer as
// /Pr#C3#BCfer. Such a custom Info key was shown as "PrÃ¼fer", and a key
// typed with an accent was written in Latin-1 (/Pr#FCfer), which other
// readers can't show. Key names are now read and written as UTF-8; a key
// that isn't UTF-8 is read byte for byte as before and can still be changed.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { makePdf } from './helpers.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';

const BASE = [
  [1, '<< /Type /Catalog /Pages 2 0 R >>'],
  [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
  [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] >>'],
];
const pdf = (info) => makePdf([{ objects: [...BASE, [5, `<< ${info} >>`]], trailer: '/Root 1 0 R /Info 5 0 R' }]);
const latin1 = (b) => Buffer.from(b).toString('latin1');

test('a UTF-8 key name is read as the name it spells', () => {
  const m = readMetadata(pdf('/Title (T) /Pr#C3#BCfer (Jane Doe)'));
  assert.equal(m.info['Prüfer'], 'Jane Doe');
  assert.ok(!('PrÃ¼fer' in m.info));
});

test('a UTF-8 key name can be changed and removed by the name it spells', () => {
  const src = pdf('/Title (T) /Pr#C3#BCfer (Jane Doe)');
  const changed = writeMetadata(src, { info: { 'Prüfer': 'Pat' } });
  assert.equal(readMetadata(changed).info['Prüfer'], 'Pat');
  assert.equal(Object.keys(readMetadata(changed).info).filter((k) => /Pr/.test(k)).length, 1, 'one key, not two');
  const removed = writeMetadata(src, { info: { 'Prüfer': null } });
  assert.ok(!latin1(removed).includes('Jane Doe'));
});

test('a new key with an accent is written as UTF-8', () => {
  const out = writeMetadata(pdf('/Title (T)'), { info: { 'Geprüft von': 'Pat' } });
  assert.match(latin1(out), /\/Gepr#C3#BCft#20von /);
  assert.equal(readMetadata(out).info['Geprüft von'], 'Pat');
});

test('a key that is not UTF-8 is read byte for byte and can still be removed', () => {
  const src = pdf('/Title (T) /Autor#E9 (Jane Doe)');
  assert.equal(readMetadata(src).info['Autoré'], 'Jane Doe');
  const removed = writeMetadata(src, { info: { 'Autoré': null } });
  assert.ok(!latin1(removed).includes('Jane Doe'));
});

test('an older revision\'s UTF-8 key is reported by the name it spells', () => {
  const src = makePdf([
    { objects: [...BASE, [5, '<< /Pr#C3#BCfer (Jane Doe) >>']], trailer: '/Root 1 0 R /Info 5 0 R' },
    { objects: [[5, '<< /Pr#C3#BCfer (Pat) >>']], trailer: '/Root 1 0 R /Info 5 0 R' },
  ]);
  const m = readMetadata(src);
  assert.equal(m.info['Prüfer'], 'Pat');
  assert.deepEqual(m.older.map((o) => [o.key, o.value]), [['Prüfer', 'Jane Doe']]);
});
