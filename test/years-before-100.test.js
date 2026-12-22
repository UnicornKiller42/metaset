// A date in the years 0 to 99, such as .NET's empty date 0001-01-01, which
// some report generators write as the creation date. Date.UTC reads such a
// year as 1900 to 1999, so the page showed 0001 as 1901 and a copy written
// in UTC (the Mac's or Chrome's style) moved it there for good.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { partsToPdf, parsePdfDate, parseIsoDate, utcMs } from '../src/text.js';
import { isoToForm, formToIso, instantOf, reZone, sameDateValue } from '../src/ui-model.js';

const utc = () => 0;

test('utcMs reads every year as written', () => {
  assert.equal(new Date(utcMs(1, 1, 1, 0, 0, 0)).toISOString(), '0001-01-01T00:00:00.000Z');
  assert.equal(new Date(utcMs(99, 12, 31, 23, 59, 59)).toISOString(), '0099-12-31T23:59:59.000Z');
  assert.equal(utcMs(2024, 2, 3, 10, 11, 12), Date.UTC(2024, 1, 3, 10, 11, 12));
});

test('the page shows year 0001 as 0001, not 1901', () => {
  for (const stored of ['D:00010101000000Z', '0001-01-01T00:00:00Z']) {
    const f = isoToForm(stored, utc);
    assert.equal(f.local, '0001-01-01T00:00:00');
    assert.equal(formToIso(f), '0001-01-01T00:00:00+00:00');
    assert.equal(instantOf(formToIso(f)), new Date('0001-01-01T00:00:00Z').getTime());
  }
  assert.equal(isoToForm('0050-06-15T12:00:00', utc).local, '0050-06-15T12:00:00');
  assert.equal(reZone({ local: '0050-06-15T12:00:00', offset: '+00:00' }, '+02:00').local, '0050-06-15T14:00:00');
});

test('0001 and 1901 are different dates', () => {
  assert.equal(sameDateValue('0001-01-01T00:00:00Z', '1901-01-01T00:00:00Z'), false);
  assert.equal(sameDateValue('0001-01-01T00:00:00Z', '0001-01-01T00:00:00+00:00'), true);
});

test('a copy written in UTC keeps the year', () => {
  const p = parsePdfDate("D:00500615120000+01'00'");
  assert.equal(partsToPdf(p, 'quartz'), "D:00500615110000Z00'00'");
  assert.equal(partsToPdf(parseIsoDate('0001-01-01T00:00:00Z'), 'skia'), "D:00010101000000+00'00'");
});
