// A key name that isn't UTF-8 is shown byte for byte, so a file can hold
// two keys that show as one name: /Pr#FCfer (Latin-1, as metaset wrote a
// new key before) and /Pr#C3#BCfer (UTF-8, as LibreOffice writes it) are
// both Prüfer. Removing or changing Prüfer touched only the first, and the
// other stayed in the copy, where it showed as Prüfer again. Every key that
// shows as the name now goes, and a changed value is kept once.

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

test('removing a name removes every key that shows as it', () => {
  const out = writeMetadata(pdf('/Title (T) /Pr#FCfer (Jane Doe) /Pr#C3#BCfer (John Roe)'), { info: { 'Prüfer': null } });
  assert.ok(!latin1(out).includes('Jane Doe'));
  assert.ok(!latin1(out).includes('John Roe'));
  assert.equal(readMetadata(out).info['Prüfer'], undefined);
});

test('changing a name leaves one key with the new value', () => {
  const out = writeMetadata(pdf('/Title (T) /Pr#FCfer (Jane Doe) /Pr#C3#BCfer (John Roe)'), { info: { 'Prüfer': 'Pat' } });
  assert.ok(!latin1(out).includes('Jane Doe'));
  assert.ok(!latin1(out).includes('John Roe'));
  assert.equal(readMetadata(out).info['Prüfer'], 'Pat');
});
