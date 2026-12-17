// File-level traits that make a copy look like it came from a real app:
// the %PDF- header, whether there is XMP, how the dates are written, the
// binary line, the Info key order and the trailer /ID. Every date style
// must still be read by metaset and by pdf.js.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata, partsToPdf, parsePdfDate, DATE_STYLES } from '../src/pdf.js';
import { resolvePreset } from '../src/presets.js';
import * as m from '../src/ui-model.js';
import { FIXTURES } from './fixtures.js';
import { makePdf, pages, pdfjsRead, pdfjs } from './helpers.js';

const latin1 = (b) => Buffer.from(b).toString('latin1');
const P = (s) => parsePdfDate(s);

describe('date styles', () => {
  const berlin = P("D:20240203101112+01'00'");
  const utc = P('D:20240203091112Z');
  const ny = P("D:20240203041112-05'00'");

  test('standard is unchanged', () => {
    assert.equal(partsToPdf(berlin), "D:20240203101112+01'00'");
    assert.equal(partsToPdf(utc), 'D:20240203091112Z');
    assert.equal(partsToPdf(berlin, 'standard'), "D:20240203101112+01'00'");
  });

  test("quartz: converted to UTC, written Z00'00'", () => {
    assert.equal(partsToPdf(berlin, 'quartz'), "D:20240203091112Z00'00'");
    assert.equal(partsToPdf(ny, 'quartz'), "D:20240203091112Z00'00'");
    assert.equal(partsToPdf(utc, 'quartz'), "D:20240203091112Z00'00'");
    assert.equal(partsToPdf(P("D:20240101003000+02'00'"), 'quartz'), "D:20231231223000Z00'00'");
  });

  test("skia (Chrome): converted to UTC, written +00'00'", () => {
    assert.equal(partsToPdf(berlin, 'skia'), "D:20240203091112+00'00'");
    assert.equal(partsToPdf(utc, 'skia'), "D:20240203091112+00'00'");
  });

  test("word: local offset +01'00', UTC as +00'00'", () => {
    assert.equal(partsToPdf(berlin, 'word'), "D:20240203101112+01'00'");
    assert.equal(partsToPdf(ny, 'word'), "D:20240203041112-05'00'");
    assert.equal(partsToPdf(utc, 'word'), "D:20240203091112+00'00'");
  });

  test("libreoffice: +01'00 without the last apostrophe, Z' at UTC", () => {
    assert.equal(partsToPdf(berlin, 'libreoffice'), "D:20240203101112+01'00");
    assert.equal(partsToPdf(ny, 'libreoffice'), "D:20240203041112-05'00");
    assert.equal(partsToPdf(utc, 'libreoffice'), "D:20240203091112Z'");
    assert.equal(partsToPdf(P("D:20240203091112+00'00'"), 'libreoffice'), "D:20240203091112Z'");
  });

  test('every style parses back to the same moment', () => {
    const ms = (p) => Date.UTC(p.y, p.mo - 1, p.d, p.h, p.mi, p.s) - (p.tz === 'Z' ? 0 : (p.tz[0] === '-' ? -1 : 1) * (+p.tz.slice(1, 3) * 60 + +p.tz.slice(4))) * 60000;
    for (const style of DATE_STYLES) {
      for (const src of [berlin, utc, ny]) {
        const back = P(partsToPdf(src, style));
        assert.ok(back, `${style}: ${partsToPdf(src, style)}`);
        assert.equal(ms(back), ms(src), `${style}: ${partsToPdf(src, style)}`);
      }
    }
  });
});

describe('writeMetadata file options', () => {
  test('pdfVersion sets the header and drops a higher catalog /Version', () => {
    const out = writeMetadata(FIXTURES.objstm.pdf(), { pdfVersion: '1.3' });
    assert.match(latin1(out.subarray(0, 9)), /^%PDF-1\.3\n/);
    assert.equal(readMetadata(out).pdfVersion, '1.3');
    assert.doesNotMatch(latin1(out), /\/ObjStm|\/XRef/);
    const withVersion = makePdf([{ objects: [[1, '<< /Type /Catalog /Pages 2 0 R /Version /1.7 >>'], ...pages(['Hi'])], trailer: '/Root 1 0 R' }]);
    const v = writeMetadata(withVersion, { pdfVersion: '1.4' });
    assert.equal(readMetadata(v).pdfVersion, '1.4');
    assert.doesNotMatch(latin1(v), /\/Version/);
    assert.throws(() => writeMetadata(FIXTURES.basic.pdf(), { pdfVersion: 'x' }), TypeError);
  });

  test('without pdfVersion the header is the file’s own', () => {
    assert.match(latin1(writeMetadata(FIXTURES.basic.pdf(), {}).subarray(0, 9)), /^%PDF-1\.4/);
  });

  test('xmp: false writes no /Metadata at all, even when the file had XMP', () => {
    const out = writeMetadata(FIXTURES.xmp.pdf(), { xmp: false, info: { Author: 'New' } });
    assert.doesNotMatch(latin1(out), /\/Metadata|xpacket|xmpmeta/);
    assert.equal(readMetadata(out).xmp, null);
  });

  test('xmpIds: word writes one uppercase GUID for both IDs; none writes none', () => {
    const w = readMetadata(writeMetadata(FIXTURES.basic.pdf(), { xmpIds: 'word' })).xmpFields;
    assert.match(w['xmpMM:DocumentID'], /^uuid:[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}$/);
    assert.equal(w['xmpMM:DocumentID'], w['xmpMM:InstanceID']);
    const r = readMetadata(writeMetadata(FIXTURES.basic.pdf(), {})).xmpFields;
    assert.match(r['xmpMM:DocumentID'], /^uuid:[0-9a-f-]{36}$/);
    assert.notEqual(r['xmpMM:DocumentID'], r['xmpMM:InstanceID']);
    const n = readMetadata(writeMetadata(FIXTURES.basic.pdf(), { xmpIds: 'none' }));
    assert.ok(n.xmp);
    assert.equal(n.xmpFields['xmpMM:DocumentID'], undefined);
  });

  test('dateStyle applies to new dates and to dates kept from the file', () => {
    const out = writeMetadata(FIXTURES.basic.pdf(), { dateStyle: 'quartz', info: { ModDate: '2024-02-03T10:11:12+01:00' } });
    const meta = readMetadata(out);
    assert.equal(meta.raw.ModDate, "D:20240203091112Z00'00'");
    assert.match(meta.raw.CreationDate, /^D:\d{14}Z00'00'$/);
    assert.equal(meta.info.ModDate, '2024-02-03T09:11:12Z');
    assert.equal(meta.xmpFields['xmp:ModifyDate'], '2024-02-03T09:11:12Z');
    assert.throws(() => writeMetadata(FIXTURES.basic.pdf(), { dateStyle: 'nope' }), TypeError);
  });

  test('binaryComment, infoOrder and trailerId', () => {
    const out = writeMetadata(FIXTURES.basic.pdf(), {
      binaryComment: '%\xc4\xe5\xf2\xe5', infoOrder: ['Title', 'Producer', 'Creator'], trailerId: 'lower',
      info: { Title: 'T', Producer: 'P', Creator: 'C' },
    });
    const s = latin1(out);
    assert.ok(s.startsWith('%PDF-1.4\n%\xc4\xe5\xf2\xe5\n'));
    const info = /\/Title \(T\) \/Producer \(P\) \/Creator \(C\)/.test(s.replace(/\s+/g, ' '));
    assert.ok(info, 'Info keys in the given order');
    const id = /\/ID \[<([0-9a-f]{32})> <([0-9a-f]{32})>\]/.exec(s);
    assert.ok(id);
    assert.equal(id[1], id[2]);
    assert.doesNotMatch(latin1(writeMetadata(FIXTURES.basic.pdf(), { trailerId: false })), /\/ID/);
  });

  test('pdf.js reads every date style to the same moment, and the text is unchanged', async () => {
    const when = '2024-02-03T10:11:12+01:00';
    const at = Date.UTC(2024, 1, 3, 9, 11, 12);
    for (const dateStyle of DATE_STYLES) {
      const out = writeMetadata(FIXTURES.basic.pdf(), { dateStyle, pdfVersion: '1.3', xmp: false, info: { CreationDate: when, ModDate: '2024-02-03T09:11:12Z' } });
      const r = await pdfjsRead(out);
      assert.deepEqual(r.text, FIXTURES.basic.text, dateStyle);
      for (const key of ['CreationDate', 'ModDate']) {
        const d = pdfjs.PDFDateString.toDateObject(r.info[key]);
        assert.equal(d?.getTime(), at, `${dateStyle} ${key}: ${r.info[key]}`);
      }
      const meta = readMetadata(out);
      assert.equal(Date.parse(meta.info.CreationDate), at, `${dateStyle}: ${meta.raw.CreationDate}`);
      assert.equal(Date.parse(meta.info.ModDate), at, `${dateStyle}: ${meta.raw.ModDate}`);
    }
  });
});

describe('presets carry file-level traits', () => {
  test('Pages and Mac Print: 1.3, no XMP, Quartz dates', () => {
    for (const id of ['pages-mac', 'mac-print']) {
      const w = resolvePreset(id).write;
      assert.equal(w.pdfVersion, '1.3');
      assert.equal(w.xmp, false);
      assert.equal(w.dateStyle, 'quartz');
      assert.equal(w.trailerId, 'lower');
    }
  });

  test('Chrome and Google Docs: 1.4, no XMP, no /ID, UTC as +00\'00\'', () => {
    for (const id of ['chrome-pdf', 'google-docs']) {
      const w = resolvePreset(id).write;
      assert.deepEqual([w.pdfVersion, w.xmp, w.dateStyle, w.trailerId], ['1.4', false, 'skia', false]);
    }
  });

  test('Word 365: 1.7 with XMP, one uppercase GUID', () => {
    const w = resolvePreset('word-m365-win').write;
    assert.deepEqual([w.pdfVersion, w.xmp, w.xmpIds, w.dateStyle], ['1.7', true, 'word', 'word']);
  });

  test('LibreOffice: header and XMP by version', () => {
    const lo = (version) => resolvePreset('libreoffice-writer', { version }).write;
    assert.deepEqual([lo('26.8.3.1-mac').pdfVersion, lo('26.8.3.1-mac').xmp], ['1.7', true]);
    assert.deepEqual([lo('24.8.4.2').pdfVersion, lo('24.8.4.2').xmp], ['1.7', false]);
    assert.deepEqual([lo('7.3').pdfVersion, lo('7.3').xmp], ['1.6', false]);
    assert.equal(lo('7.6.4.1').dateStyle, 'libreoffice');
    assert.equal(lo('7.6.4.1').xmpIds, 'none');
  });

  test('LaTeX: 1.5 for TeX Live 2024, 1.7 for 2025, the banner names the year', () => {
    assert.equal(resolvePreset('latex').write.pdfVersion, '1.5');
    assert.match(resolvePreset('latex').expected['PTEX.Fullbanner'], /TeX Live 2024/);
    const t25 = resolvePreset('latex', { pdftex: '26-tl2025' });
    assert.equal(t25.write.pdfVersion, '1.7');
    assert.match(t25.expected['PTEX.Fullbanner'], /TeX Live 2025/);
  });

  test('Office kinds get no PDF write options, only their date style', () => {
    assert.deepEqual(resolvePreset('word-m365-win', {}, 'docx').write, { officeDates: 'minute', datesResearched: true });
    for (const kind of ['docx', 'xlsx', 'pptx']) {
      for (const id of ['word-m365-win', 'libreoffice-writer']) {
        const w = resolvePreset(id, {}, kind).write;
        for (const k of ['pdfVersion', 'xmp', 'dateStyle', 'infoOrder', 'trailerId']) assert.ok(!(k in w), `${id} ${kind} ${k}`);
      }
    }
  });
});

describe('the UI with a preset', () => {
  const fields = m.fieldList('pdf');
  const at = (minutes) => () => minutes;

  test('Quartz moves both dates to UTC, same moment', () => {
    const form = m.formFromValues(fields, { CreationDate: '2024-02-03T10:11:12+01:00', ModDate: '2024-02-04T10:00:00+01:00' }, at(60));
    const out = m.datesForPreset(fields, form, resolvePreset('pages-mac'), at(60));
    assert.deepEqual(out.CreationDate, { local: '2024-02-03T09:11:12', offset: 'Z' });
    assert.deepEqual(out.ModDate, { local: '2024-02-04T09:00:00', offset: 'Z' });
  });

  test('Chrome moves dates to +00:00; Word to this device’s zone', () => {
    const form = { ...m.formFromValues(fields, {}, at(60)), CreationDate: { local: '2024-02-03T09:11:12', offset: 'Z' } };
    assert.deepEqual(m.datesForPreset(fields, form, resolvePreset('chrome-pdf'), at(60)).CreationDate, { local: '2024-02-03T09:11:12', offset: '+00:00' });
    assert.deepEqual(m.datesForPreset(fields, form, resolvePreset('word-m365-win'), at(60)).CreationDate, { local: '2024-02-03T10:11:12', offset: '+01:00' });
  });

  test('without a preset Save hands over exactly what buildChanges does', () => {
    const initial = m.formFromValues(fields, { Author: 'A', CreationDate: '2024-02-03T10:11:12+01:00' }, at(60));
    const form = { ...initial, Author: 'B' };
    assert.deepEqual(m.changesForSave(fields, initial, form), m.buildChanges(fields, initial, form));
    assert.deepEqual(m.changesForSave(fields, initial, form, { preset: resolvePreset('pages-mac'), removeAll: true }), m.buildChanges(fields, initial, form, { removeAll: true }));
  });

  test('with a preset Save also sends untouched dates and the file options', () => {
    const initial = m.formFromValues(fields, { CreationDate: '2024-02-03T09:11:12Z' }, at(60));
    const form = m.formWithPreset(fields, initial, resolvePreset('pages-mac'), at(60));
    const c = m.changesForSave(fields, initial, form, { preset: resolvePreset('pages-mac') });
    assert.equal(c.info.CreationDate, '2024-02-03T09:11:12Z');
    assert.equal(c.info.Creator, 'Pages');
    assert.equal(c.write.dateStyle, 'quartz');
  });

  test('empty dates stay empty', () => {
    const form = m.formFromValues(fields, {}, at(60));
    assert.equal(m.datesForPreset(fields, form, resolvePreset('pages-mac'), at(60)).CreationDate.local, '');
  });

  test('the "Matches a real file" line in plain words', () => {
    assert.equal(m.presetMatchLine(resolvePreset('pages-mac'), at(60)),
      "Matches a real Pages file: PDF version 1.3 in the header, no XMP block, both times in UTC, written as Z00'00'.");
    assert.equal(m.presetMatchLine(resolvePreset('word-m365-win'), at(60)),
      "Matches a real Microsoft Word for Microsoft 365 file: PDF version 1.7 in the header, an XMP block with one ID in capitals, as Word writes it, both times in your time zone, written as +01'00'.");
    assert.match(m.presetMatchLine(resolvePreset('libreoffice-writer', { version: '7.6.4.1' }), at(-300)), /only a created time in your time zone, written as -05'00 with no closing apostrophe\.$/);
    assert.match(m.presetMatchLine(resolvePreset('google-docs'), at(60)), /PDF version 1\.4 in the header, no XMP block, no dates\.$/);
    assert.equal(m.presetMatchLine(null), null);
  });

  test('what the app saves with the Pages preset reads like a Pages file', () => {
    const r = resolvePreset('pages-mac');
    const input = FIXTURES.xmp.pdf();
    const before = readMetadata(input);
    const values = before.info;
    const initial = m.formFromValues(fields, values, at(60));
    const form = m.formWithPreset(fields, initial, r, at(60));
    const changes = m.changesForSave(fields, initial, form, { preset: r });
    assert.deepEqual(changes.write, r.write);
    const out = writeMetadata(input, { ...changes.write, info: changes.info });
    const s = latin1(out);
    assert.ok(s.startsWith('%PDF-1.3\n'));
    assert.doesNotMatch(s, /\/Metadata|xpacket/);
    const after = readMetadata(out);
    assert.equal(after.info.Creator, 'Pages');
    for (const k of ['CreationDate', 'ModDate']) if (after.raw[k]) assert.match(after.raw[k], /^D:\d{14}Z00'00'$/);
  });
});
