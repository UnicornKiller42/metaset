// Patch 53 reads years 0 to 99 as written, so a moment can now fall in the
// year 0 or before once it is moved to another zone: 0001-01-01T00:00:00Z
// (.NET's empty date) is 31 December of the year 0 west of UTC. A date
// field (datetime-local) takes no year below 1, and no PDF date can hold a
// negative year, so such a date stays in the zone it was stored in.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parsePdfDate, parseIsoDate, partsToPdf } from '../src/text.js';
import { isoToForm, formToIso, instantOf, reZone } from '../src/ui-model.js';

const newYork = () => -300;
const utc = () => 0;

test('a PDF date written in UTC never gets a negative year', () => {
  const p = parsePdfDate("D:00000101000000+01'00'");
  for (const style of ['quartz', 'skia']) {
    const out = partsToPdf(p, style);
    assert.equal(out, "D:00000101000000+01'00'");
    assert.deepEqual(parsePdfDate(out), p);
  }
  assert.equal(partsToPdf(parseIsoDate('0001-01-01T00:00:00+01:00'), 'quartz'), "D:00001231230000Z00'00'");
  assert.equal(partsToPdf(parsePdfDate("D:99991231230000-02'00'"), 'skia'), "D:99991231230000-02'00'");
});

test('the date field shows 0001-01-01 west of UTC in its stored zone', () => {
  const f = isoToForm('0001-01-01T00:00:00Z', newYork);
  assert.deepEqual(f, { local: '0001-01-01T00:00:00', offset: 'Z' });
  assert.equal(instantOf(formToIso(f)), new Date('0001-01-01T00:00:00Z').getTime());
  assert.deepEqual(isoToForm('0001-01-01T00:00:00+01:00', utc), { local: '0001-01-01T00:00:00', offset: '+01:00' });
  assert.equal(isoToForm('2024-02-03T10:11:12Z', newYork).local, '2024-02-03T05:11:12');
});

test('a date in the year 0 is left as stored, not shown wrong', () => {
  for (const stored of ['0000-06-01T00:00:00Z', '0000-01-01T00:00:00', "D:00000101000000+01'00'"]) {
    const f = isoToForm(stored, utc);
    assert.equal(f.local, '');
    assert.equal(f.invalid, stored);
  }
});

test('moving a date to another zone never leaves the year 1', () => {
  const d = { local: '0001-01-01T00:00:00', offset: 'Z' };
  assert.deepEqual(reZone(d, '-05:00'), d);
  assert.deepEqual(reZone(d, '+05:00'), { local: '0001-01-01T05:00:00', offset: '+05:00' });
});
