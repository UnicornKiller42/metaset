// The UI's pure logic: dates between the stored form and the form inputs,
// the form turned into writer changes, warnings, and the old values the
// read-back check looks for.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import * as m from '../src/ui-model.js';
import { resolvePreset } from '../src/presets.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { detectKind, splitOfficeChanges, UnsupportedError } from '../src/ui-formats.js';
import { FIXTURES } from './fixtures.js';

const at = (minutes) => () => minutes;
// Berlin-like: UTC+2 from the last Sunday of March 01:00 UTC to the last Sunday of October 01:00 UTC, else UTC+1.
const berlin = (ms) => {
  const y = new Date(ms).getUTCFullYear();
  const lastSunday = (mo) => {
    const d = new Date(Date.UTC(y, mo + 1, 0, 1));
    return d.getTime() - d.getUTCDay() * 86400000;
  };
  return ms >= lastSunday(2) && ms < lastSunday(9) ? 120 : 60;
};

describe('dates: stored value -> form', () => {
  test('shown in the device time zone, same moment', () => {
    assert.deepEqual(m.isoToForm('2024-02-03T10:11:12+01:00', at(60)), { local: '2024-02-03T10:11:12', offset: '+01:00' });
    assert.deepEqual(m.isoToForm('2024-02-03T09:11:12Z', at(60)), { local: '2024-02-03T10:11:12', offset: '+01:00' });
    assert.deepEqual(m.isoToForm('2024-02-03T10:11:12+01:00', at(-300)), { local: '2024-02-03T04:11:12', offset: '-05:00' });
    assert.deepEqual(m.isoToForm('2024-02-03T23:30:00-02:00', at(330)), { local: '2024-02-04T07:00:00', offset: '+05:30' });
  });

  test('daylight saving: the offset of that date, not of today', () => {
    assert.deepEqual(m.isoToForm('2024-07-01T10:00:00Z', berlin), { local: '2024-07-01T12:00:00', offset: '+02:00' });
    assert.deepEqual(m.isoToForm('2024-12-01T10:00:00Z', berlin), { local: '2024-12-01T11:00:00', offset: '+01:00' });
  });

  test('PDF date strings are read too', () => {
    assert.deepEqual(m.isoToForm("D:20240203101112+01'00'", at(60)), { local: '2024-02-03T10:11:12', offset: '+01:00' });
  });

  test('no zone stored: the clock time is kept', () => {
    assert.deepEqual(m.isoToForm('2024-07-01T10:00:00', berlin), { local: '2024-07-01T10:00:00', offset: '+02:00', noZone: true });
  });

  test('empty and unreadable', () => {
    assert.equal(m.isoToForm('', at(60)).local, '');
    assert.equal(m.isoToForm('yesterday', at(60)).invalid, 'yesterday');
  });

  test('a day the month does not have is unreadable, not the next month', () => {
    assert.equal(m.isoToForm('2023-02-29T10:00:00Z', at(60)).invalid, '2023-02-29T10:00:00Z');
    assert.equal(m.isoToForm("D:20240431101112+01'00'", at(60)).invalid, "D:20240431101112+01'00'");
  });

  test('a zone past 23 hours is unreadable, not taken as UTC', () => {
    assert.equal(m.isoToForm('2024-01-02T03:04:05+25:00', at(60)).invalid, '2024-01-02T03:04:05+25:00');
  });
});

describe('dates: form -> stored value', () => {
  test('ISO 8601 with the chosen offset; seconds added when the input has none', () => {
    assert.equal(m.formToIso({ local: '2024-02-03T10:11:12', offset: '+01:00' }), '2024-02-03T10:11:12+01:00');
    assert.equal(m.formToIso({ local: '2024-02-03T10:11', offset: '-05:30' }), '2024-02-03T10:11:00-05:30');
    assert.equal(m.formToIso({ local: '2024-02-03T10:11:12', offset: 'Z' }), '2024-02-03T10:11:12Z');
    assert.equal(m.formToIso({ local: '2024-02-03T10:11:12.5', offset: '+00:00' }), '2024-02-03T10:11:12+00:00');
  });

  test('empty is null, unreadable is undefined', () => {
    assert.equal(m.formToIso({ local: '', offset: '+01:00' }), null);
    assert.equal(m.formToIso(null), null);
    assert.equal(m.formToIso({ local: '2024-13-03T10:11', offset: '+01:00' }), undefined);
    assert.equal(m.formToIso({ local: '2024-02-03T10:11', offset: '+1' }), undefined);
  });

  test('round trip through the form keeps the moment', () => {
    for (const iso of ['2024-02-03T10:11:12+01:00', '2023-07-30T23:59:59-07:00', '2020-02-29T00:00:00Z']) {
      for (const off of [at(0), at(60), at(-480), at(345), berlin]) {
        assert.equal(m.instantOf(m.formToIso(m.isoToForm(iso, off))), m.instantOf(iso), `${iso}`);
      }
    }
  });

  test('switching the zone keeps the moment', () => {
    const d = { local: '2024-02-03T10:11:12', offset: '+01:00' };
    assert.deepEqual(m.reZone(d, 'Z'), { local: '2024-02-03T09:11:12', offset: 'Z' });
    assert.deepEqual(m.reZone(d, '-08:00'), { local: '2024-02-03T01:11:12', offset: '-08:00' });
    assert.deepEqual(m.reZone({ local: '', offset: '+01:00' }, 'Z'), { local: '', offset: 'Z' });
  });

  test('the device offset for a wall-clock time follows daylight saving', () => {
    assert.equal(m.deviceOffsetForWall('2024-07-01T12:00:00', berlin), '+02:00');
    assert.equal(m.deviceOffsetForWall('2024-01-01T12:00:00', berlin), '+01:00');
  });

  test('offset list: UTC as Z and as +00:00, India, Nepal', () => {
    const v = m.OFFSETS.map((o) => o.value);
    for (const x of ['Z', '+00:00', '+05:30', '+05:45', '-12:00', '+14:00']) assert.ok(v.includes(x), x);
    assert.equal(new Set(v).size, v.length);
    assert.equal(m.parseOffset('-05:30'), -330);
    assert.equal(m.parseOffset('Z'), 0);
    assert.equal(m.parseOffset('+25:00'), null);
  });

  test('what the form produces is what the PDF writer stores', () => {
    const iso = m.formToIso({ local: '2024-02-03T10:11', offset: '+01:00' });
    const out = writeMetadata(FIXTURES.basic.pdf(), { info: { CreationDate: iso, ModDate: m.formToIso({ local: '2024-02-04T08:00:00', offset: 'Z' }) } });
    const meta = readMetadata(out);
    assert.equal(meta.info.CreationDate, '2024-02-03T10:11:00+01:00');
    assert.equal(meta.raw.CreationDate, "D:20240203101100+01'00'");
    assert.equal(meta.info.ModDate, '2024-02-04T08:00:00Z');
  });
});

describe('form -> changes', () => {
  const fields = m.fieldList('pdf', { Company: 'Oldco' });
  const values = { Author: 'Alice', Producer: 'Old Lib', CreationDate: '2011-02-03T04:05:06+01:00', ModDate: '2011-03-04T05:06:07Z', Company: 'Oldco' };
  const initial = () => m.formFromValues(fields, values, at(60));

  test('custom keys become "other" fields', () => {
    const f = fields.find((x) => x.key === 'Company');
    assert.equal(f.group, 'other');
    assert.equal(f.custom, true);
    assert.equal(m.fieldList('docx', { 'custom: Client': 'x' }).find((x) => x.custom).label, 'Client');
  });

  test('nothing touched: no changes, even though dates are shown in another zone', () => {
    const i = initial();
    assert.equal(i.ModDate.offset, '+01:00');
    assert.deepEqual(m.buildChanges(fields, i, structuredClone(i)), { removeAll: false, info: {}, invalid: [] });
  });

  test('set, remove, add, dates', () => {
    const i = initial();
    const c = structuredClone(i);
    c.Author = 'Grace Newauthor';
    c.Producer = '';
    c.Title = 'Bewerbung';
    c.Company = '';
    c.CreationDate = { local: '2024-02-03T10:11:12', offset: '+01:00' };
    c.ModDate = { local: '', offset: '+01:00' };
    c['PTEX.Fullbanner'] = 'This is pdfTeX';
    assert.deepEqual(m.buildChanges(fields, i, c).info, {
      Author: 'Grace Newauthor', Producer: null, Title: 'Bewerbung', Company: null,
      CreationDate: '2024-02-03T10:11:12+01:00', ModDate: null, 'PTEX.Fullbanner': 'This is pdfTeX',
    });
  });

  test('a zone change alone is a change; the same moment re-zoned is not', () => {
    const i = initial();
    const c = structuredClone(i);
    c.CreationDate = m.reZone(c.CreationDate, 'Z');
    assert.deepEqual(m.buildChanges(fields, i, c).info, { CreationDate: '2011-02-03T03:05:06Z' });
  });

  test('a date set where there was none', () => {
    const i = m.formFromValues(fields, {}, at(60));
    const c = structuredClone(i);
    c.ModDate = { local: '2024-01-01T00:00', offset: '+01:00' };
    assert.deepEqual(m.buildChanges(fields, i, c).info, { ModDate: '2024-01-01T00:00:00+01:00' });
  });

  test('unreadable dates are left out and reported', () => {
    const i = initial();
    const c = structuredClone(i);
    c.ModDate = { local: '2024-02-30T99:00', offset: '+01:00' };
    const r = m.buildChanges(fields, i, c);
    assert.deepEqual(r.info, {});
    assert.deepEqual(r.invalid, ['ModDate']);
  });

  test('remove all', () => {
    assert.deepEqual(m.buildChanges(fields, initial(), initial(), { removeAll: true }), { removeAll: true, info: {}, invalid: [] });
  });

  test('a PDF date on a day its month does not have is shown and kept as written', () => {
    const bytes = FIXTURES.basic.pdf();
    const s = Buffer.from(bytes).toString('latin1').replace("D:20110203040506+01'00'", "D:20110230040506+01'00'");
    const pdf = new Uint8Array(Buffer.from(s, 'latin1'));
    const before = readMetadata(pdf);
    assert.equal(before.info.CreationDate, "D:20110230040506+01'00'");
    const fl = m.fieldList('pdf', before.info);
    const i = m.formFromValues(fl, before.info);
    assert.equal(i.CreationDate.invalid, "D:20110230040506+01'00'");
    const c = structuredClone(i);
    c.Title = 'New title';
    for (const dateStyle of ['standard', 'word']) {
      const out = writeMetadata(pdf, { ...m.buildChanges(fl, i, c), dateStyle });
      assert.equal(readMetadata(out).info.CreationDate, "D:20110230040506+01'00'", dateStyle);
    }
  });

  test('the changes work with the PDF writer', () => {
    const bytes = FIXTURES.basic.pdf();
    const before = readMetadata(bytes);
    const fl = m.fieldList('pdf', before.info);
    const i = m.formFromValues(fl, before.info);
    const c = structuredClone(i);
    c.Author = 'Grace Newauthor';
    c.Keywords = '';
    const meta = readMetadata(writeMetadata(bytes, m.buildChanges(fl, i, c)));
    assert.equal(meta.info.Author, 'Grace Newauthor');
    assert.equal(meta.info.Keywords, undefined);
    assert.equal(meta.info.Title, before.info.Title);
    assert.equal(meta.info.CreationDate, before.info.CreationDate);
    assert.equal(meta.info.ModDate, before.info.ModDate);
  });

  test('values after the changes', () => {
    assert.deepEqual(m.valuesAfter({ a: '1', b: '2' }, { info: { a: null, c: '3' } }), { b: '2', c: '3' });
    assert.deepEqual(m.valuesAfter({ a: '1' }, { removeAll: true, info: {} }), {});
  });

  test('Office changes are split into core, app and custom', () => {
    assert.deepEqual(splitOfficeChanges({ creator: 'A', Application: 'Microsoft Office Word', 'custom: Client': null, modified: '2024-01-01T00:00:00Z' }), {
      core: { creator: 'A', modified: '2024-01-01T00:00:00Z' }, app: { Application: 'Microsoft Office Word' }, custom: { Client: null },
    });
  });

  test('file kinds', () => {
    const pdf = new Uint8Array(Buffer.from('%PDF-1.4\n'));
    const zip = new Uint8Array([0x50, 0x4b, 3, 4]);
    assert.equal(detectKind('x.bin', pdf), 'pdf');
    assert.equal(detectKind('CV.docx', zip), 'office');
    assert.equal(detectKind('Sheet.XLSX', zip), 'office');
    assert.throws(() => detectKind('old.doc', zip), UnsupportedError);
    assert.throws(() => detectKind('photo.jpg', new Uint8Array([0xff, 0xd8])), UnsupportedError);
  });
});

describe('warnings', () => {
  const fields = m.fieldList('pdf');
  const now = new Date('2026-12-16T12:00:00Z');
  const form = (over) => ({
    ...m.formFromValues(fields, { Author: 'A', Creator: 'Writer', Producer: 'LibreOffice 26.8.3.1 (AARCH64)', CreationDate: '2026-11-01T10:00:00+01:00' }, at(60)),
    ...over,
  });
  const ids = (list) => list.map((w) => w.id);

  test('none for a plain, consistent form', () => {
    assert.deepEqual(m.checkForm(fields, form(), { now }), []);
  });

  test('modified before created, with a fix', () => {
    const w = m.checkForm(fields, form({ ModDate: { local: '2026-10-01T10:00:00', offset: '+01:00' } }), { now });
    assert.deepEqual(ids(w), ['modified-before-created']);
    assert.deepEqual(w[0].action, { label: 'Use the created time for both', type: 'copy', key: 'ModDate', from: 'CreationDate' });
    assert.doesNotMatch(w[0].text, /safe/i);
  });

  test('dates in the future (a few minutes of slack)', () => {
    assert.deepEqual(ids(m.checkForm(fields, form({ CreationDate: { local: '2027-01-01T00:00:00', offset: '+01:00' } }), { now })), ['future-CreationDate']);
    assert.deepEqual(ids(m.checkForm(fields, form({ CreationDate: { local: '2026-12-16T13:02:00', offset: '+01:00' } }), { now })), []);
  });

  test('a field the preset app leaves empty', () => {
    const preset = resolvePreset('libreoffice-writer');
    const w = m.checkForm(fields, form({ ModDate: { local: '2026-11-02T10:00:00', offset: '+01:00' } }), { now, preset });
    assert.deepEqual(ids(w), ['absent-ModDate']);
    assert.match(w[0].text, /LibreOffice Writer normally leaves “Last changed” empty/);
    assert.deepEqual(w[0].action, { label: 'Remove it', type: 'clear', key: 'ModDate' });
    const g = m.checkForm(fields, form(), { now, preset: resolvePreset('google-docs') });
    assert.deepEqual(ids(g), ['absent-Creator', 'absent-Author', 'absent-CreationDate']);
  });

  test('UTC apps: a local zone is flagged, and Z vs +00:00 matter', () => {
    const chrome = resolvePreset('chrome-pdf');
    const f = form({ ModDate: { local: '2026-11-01T10:00:00', offset: '+01:00' } });
    const w = m.checkForm(fields, f, { now, preset: chrome });
    assert.deepEqual(ids(w), ['zone-CreationDate', 'zone-ModDate']);
    assert.deepEqual(w[0].action, { label: 'Switch to UTC', type: 'zone', key: 'CreationDate', value: '+00:00' });
    const utc = { CreationDate: { local: '2026-11-01T09:00:00', offset: '+00:00' }, ModDate: { local: '2026-11-01T09:00:00', offset: '+00:00' } };
    assert.deepEqual(m.checkForm(fields, form(utc), { now, preset: chrome }), []);
    assert.deepEqual(ids(m.checkForm(fields, form(utc), { now, preset: resolvePreset('pages-mac') })), ['zone-CreationDate', 'zone-ModDate']);
  });

  test('apps that write one time for both dates', () => {
    const f = form({ ModDate: { local: '2026-11-03T10:00:00', offset: '+01:00' } });
    assert.deepEqual(ids(m.checkForm(fields, f, { now, preset: resolvePreset('word-m365-win') })), ['same-dates']);
    assert.deepEqual(ids(m.checkForm(fields, f, { now })), []);
  });

  test('a field the app always writes', () => {
    const w = m.checkForm(fields, form({ ModDate: form().CreationDate }), { now, preset: resolvePreset('latex') });
    assert.deepEqual(ids(w), ['expected-PTEX.Fullbanner']);
    assert.equal(w[0].action.type, 'add');
  });

  test('remove all: no warnings; Office with Word: none when the seconds are already 00', () => {
    assert.deepEqual(m.checkForm(fields, form({ ModDate: { local: '2000-01-01T00:00', offset: 'Z' } }), { now, removeAll: true }), []);
    const of = m.fieldList('docx');
    const f = m.formFromValues(of, { created: '2026-11-01T10:00:00Z', modified: '2026-11-02T10:00:00Z' }, at(60));
    assert.deepEqual(m.checkForm(of, f, { now, preset: resolvePreset('word-m365-win', {}, 'docx'), kind: 'docx' }), []);
  });
});

describe('filled form values', () => {
  test('an empty date is not filled, though it keeps its zone', () => {
    const of = m.fieldList('docx');
    const f = m.formFromValues(of, { created: '2026-11-01T10:00:00Z' }, at(60));
    assert.equal(typeof f.lastPrinted, 'object');
    assert.equal(m.isFilled(f.lastPrinted), false);
    assert.equal(m.isFilled(f.created), true);
    assert.equal(m.isFilled(''), false);
    assert.equal(m.isFilled('Jane'), true);
    assert.equal(m.isFilled(undefined), false);
  });
});

describe('old values to look for after saving', () => {
  const fields = m.fieldList('pdf');

  test('changed and removed values, dates as clock-time digits and ISO', () => {
    const old = { Author: 'Alice Oldauthor', Producer: 'Old Lib 2.1', CreationDate: "D:20110203040506+01'00'", Title: 'Kept Title', Trapped: 'False' };
    const after = { Author: 'Grace', Title: 'Kept Title', CreationDate: '2024-02-03T10:11:12+01:00' };
    const items = m.oldValuesToCheck(fields, old, after);
    assert.deepEqual(items.map((i) => i.terms), [['Alice Oldauthor'], ['Old Lib 2.1'], ['20110203040506', '2011-02-03T04:05:06']]);
    assert.equal(items[0].label, 'Author');
  });

  test('values kept on purpose, or part of a new value, are not searched', () => {
    const items = m.oldValuesToCheck(fields, { Author: 'Jane', CreationDate: '2024-02-03T10:11:12Z' }, { Author: 'Jane Doe', CreationDate: '2024-02-03T10:11:12Z' });
    assert.deepEqual(items, []);
  });

  test('XMP values: strings and lists, technical ones skipped, duplicates once', () => {
    const items = m.oldValuesToCheck(fields, { Author: 'Alice' }, {}, [
      ['dc:creator', ['Alice', 'Xmp Person']], ['dc:format', 'application/pdf'], ['xmp:CreateDate', '2012-03-04T05:06:07+01:00'],
      ['xmpMM:DocumentID', 'uuid:1111'], ['pdf:PDFVersion', '1.7'],
    ]);
    assert.deepEqual(items.map((i) => i.terms), [['Alice'], ['Xmp Person'], ['20120304050607', '2012-03-04T05:06:07'], ['uuid:1111']]);
  });

  test('values from an earlier revision are marked older, dates included', () => {
    const items = m.oldValuesToCheck(fields, { Author: 'Alice' }, { Author: 'Alice' }, [], [
      { key: 'Author', raw: 'A. Draft' }, { key: 'ModDate', raw: "D:20110203040506+01'00'" }, { key: 'Author', raw: 'Alice' },
    ]);
    assert.deepEqual(items.map((i) => [i.label, i.terms, i.older, i.date]), [
      ['Author, earlier version', ['A. Draft'], true, false],
      ['Last changed, earlier version', ['20110203040506', '2011-02-03T04:05:06'], true, true],
    ]);
  });
});

describe('the page: verdict, changed rows, tiles', () => {
  const chromeUa = 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36';

  test('the sample CV: who, app and a time to the second', () => {
    assert.equal(m.verdictLine('pdf', { Author: 'Jane Doe', Creator: chromeUa, Producer: 'Skia/PDF m142', CreationDate: '2026-11-03T09:15:12+00:00', Title: 'CV' }),
      'This file names Jane Doe, says it came from Chrome on a Mac, and dates itself to the second.');
  });

  test('Office: several names, LibreOffice on a Mac, minutes only', () => {
    const v = m.verdictLine('docx', {
      creator: 'Jane Doe', lastModifiedBy: 'J. Doe (draft)', Company: 'Example Widgets Ltd.',
      Application: 'LibreOffice/26.8.3.1$MacOSX_AARCH64 LibreOffice_project/861effc', created: '2026-11-03T09:15:00Z',
    });
    assert.equal(v, 'This file names Jane Doe, J. Doe (draft) and one more name, says it came from LibreOffice on a Mac, and dates itself to the minute.');
    assert.equal(m.verdictLine('docx', { creator: 'Jane', lastModifiedBy: 'Jane' }), 'This file names Jane.');
  });

  test('sparse and empty files', () => {
    assert.equal(m.verdictLine('pdf', {}), 'This file says nothing about who made it, with which app, or when.');
    assert.equal(m.verdictLine('pdf', { Author: '  ', Title: '' }), 'This file says nothing about who made it, with which app, or when.');
    assert.equal(m.verdictLine('pdf', { Title: 'Report' }), 'Here is what this file says about who made it.');
    assert.equal(m.verdictLine('pdf', { Author: 'A' }), 'This file names A.');
    assert.equal(m.verdictLine('pdf', { Producer: 'Skia/PDF m142', ModDate: '2026-11-03' }), 'This file says it came from Chrome and carries a date.');
    assert.equal(m.verdictLine('pdf', { ModDate: 'not a date' }), 'This file carries a date.');
  });

  test('long values are cut, and nothing says “safe”', () => {
    const v = m.verdictLine('pdf', { Author: 'A'.repeat(80), Creator: 'Some Very Long Custom Toolchain Name Version 12.3.4.5 Build 777' });
    assert.match(v, /names A{39}… and says it came from Some Very Long Custom Toolchain Name Ve…\.$/);
    for (const x of [v, m.verdictLine('pdf', {}), m.verdictLine('pdf', { Title: 'x' })]) assert.doesNotMatch(x, /safe/i);
  });

  test('app short names', () => {
    assert.equal(m.appShortName(chromeUa), 'Chrome on a Mac');
    assert.equal(m.appShortName(chromeUa.replace('Macintosh; Intel Mac OS X 10_15_7', 'Windows NT 10.0; Win64; x64')), 'Chrome on Windows');
    assert.equal(m.appShortName('Microsoft® Word for Microsoft 365'), 'Word');
    assert.equal(m.appShortName('Microsoft Excel'), 'Excel');
    assert.equal(m.appShortName('Microsoft Office Word'), 'Word');
    assert.equal(m.appShortName('Pages'), 'Pages');
    assert.equal(m.appShortName('LaTeX with hyperref'), 'LaTeX');
    assert.equal(m.appShortName(''), null);
  });

  test('changed keys: text as typed, dates by moment and zone', () => {
    const fields = m.fieldList('pdf');
    const initial = m.formFromValues(fields, { Author: 'A', CreationDate: '2026-11-03T09:15:12Z' }, at(60));
    assert.deepEqual([...m.changedKeys(fields, initial, structuredClone(initial))], []);
    const form = { ...initial, Author: 'B', Title: '', CreationDate: m.reZone(initial.CreationDate, 'Z') };
    assert.deepEqual([...m.changedKeys(fields, initial, form)], ['Author', 'CreationDate']);
    // UTC written as +00:00 or as Z reads the same, so it is not a change to show.
    const utc = m.formFromValues(fields, { CreationDate: '2026-11-03T09:15:12+00:00' }, at(0));
    assert.deepEqual([...m.changedKeys(fields, utc, { ...utc, CreationDate: m.reZone(utc.CreationDate, 'Z') })], []);
    assert.ok(m.sameDateValue('2026-11-03T09:15:12Z', "D:20261103091512+00'00'"));
    assert.ok(!m.sameDateValue('2026-11-03T10:15:12+01:00', '2026-11-03T09:15:12Z'));
    assert.ok(m.sameDateValue(null, ''));
  });

  test('warnings name the row they belong to', () => {
    const fields = m.fieldList('pdf');
    const form = m.formFromValues(fields, { CreationDate: '2026-11-03T09:15:12Z', ModDate: '2026-11-01T09:15:12Z' }, at(60));
    const w = m.checkForm(fields, form, { now: new Date('2026-12-16T12:00:00Z'), preset: resolvePreset('latex') });
    assert.deepEqual(w.map((x) => [x.id, x.key]), [['modified-before-created', 'ModDate'], ['expected-PTEX.Fullbanner', undefined]]);
  });

  test('tiles: short marks from the preset id, by file kind, with a fallback', () => {
    assert.deepEqual(m.presetTile('pages-mac'), { sym: 'Pg', name: 'Pages', os: 'Mac' });
    assert.deepEqual(m.presetTile('word-m365-win', 'xlsx'), { sym: 'Xl', name: 'Excel', os: null });
    assert.deepEqual(m.presetTile('word-m365-win', 'docx'), { sym: 'Wd', name: 'Word', os: null });
    assert.deepEqual(m.presetTile('new-app', 'pdf', 'Quill Writer (Linux)'), { sym: 'Qu', name: 'Quill Writer', os: null });
  });

  test('the change count', () => {
    assert.equal(m.changeCountText(0), 'No changes yet.');
    assert.equal(m.changeCountText(1), '1 change.');
    assert.equal(m.changeCountText(3), '3 changes.');
    assert.equal(m.changeCountText(3, true), 'Everything will be removed.');
  });
});
