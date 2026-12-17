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
import { makePdf, pages, stream, pdfjsRead, pdfjs } from './helpers.js';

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

  test('Office kinds get no PDF write options, only their date style (and Office\'s zip headers)', () => {
    assert.deepEqual(resolvePreset('word-m365-win', {}, 'docx').write, { officeDates: 'minute', datesResearched: true, zip: { versionMadeBy: 45, flags: 6, dosEpoch: true } });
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
      "Matches a real Pages file: PDF version 1.3 in the header, no XMP block, both times in UTC, written as Z00'00'. The objects, cross-reference table and trailer are laid out as Quartz writes them.");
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

// The Info dictionary and trailer exactly as macOS Quartz PDFContext lays
// them out, copied from real files that ship with macOS: Pages.app's
// Acknowledgments.pdf (macOS 13.3.1) and liquiddetectiond's
// lockScreenLiquidDetection.pdf (macOS 11.5). Tokens are joined by a space,
// or by a newline once the line is already 73 or more bytes long; the /ID
// is two lowercase hex strings inside "[ ... ]"; xref lines end " \n".
describe('Quartz byte layout (syntax: quartz)', () => {
  const quartz = resolvePreset('pages-mac').write;
  // Both sample files are from before macOS 26.4, so they use the older key order.
  const OLDER = ['Title', 'Producer', 'Creator', 'CreationDate', 'ModDate'];
  const write = (info, infoOrder = OLDER) => latin1(writeMetadata(FIXTURES.basic.pdf(), { ...quartz, infoOrder, removeAll: true, info }));
  const infoObject = (s) => {
    const n = /\/Info (\d+) 0 R/.exec(s.slice(s.lastIndexOf('trailer')))[1];
    const at = s.lastIndexOf(`\n${n} 0 obj\n`) + 1;
    return s.slice(at, s.indexOf('endobj\n', at) + 7).replace(/^\d+ 0 obj/, 'N 0 obj');
  };

  test('the presets ask for it', () => {
    for (const id of ['pages-mac', 'mac-print']) assert.equal(resolvePreset(id).write.syntax, 'quartz');
    for (const id of ['chrome-pdf', 'word-m365-win', 'latex']) assert.equal(resolvePreset(id).write.syntax, undefined);
  });

  test('Info as Pages writes it (Title, Producer, Creator, dates; a line break before >>)', () => {
    const s = write({
      Title: 'Acknowledgments_macOS', Producer: 'macOS Version 13.3.1 (Build 22E261) Quartz PDFContext',
      Creator: 'Pages', CreationDate: '2023-05-10T17:54:10Z', ModDate: '2023-05-10T17:54:10Z',
    });
    assert.equal(infoObject(s),
      'N 0 obj\n<< /Title (Acknowledgments_macOS) /Producer (macOS Version 13.3.1 \\(Build 22E261\\) Quartz PDFContext)\n'
      + "/Creator (Pages) /CreationDate (D:20230510175410Z00'00') /ModDate (D:20230510175410Z00'00')\n>>\nendobj\n");
  });

  test('Info with only Producer and dates, the break after /CreationDate', () => {
    const s = write({ Producer: 'macOS Version 11.5 (Build 20G23) Quartz PDFContext', CreationDate: '2021-07-06T21:18:32Z', ModDate: '2021-07-06T21:18:32Z' });
    assert.equal(infoObject(s),
      'N 0 obj\n<< /Producer (macOS Version 11.5 \\(Build 20G23\\) Quartz PDFContext) /CreationDate\n'
      + "(D:20210706211832Z00'00') /ModDate (D:20210706211832Z00'00') >>\nendobj\n");
  });

  test('trailer, /ID and xref lines', () => {
    const s = write({ Producer: 'macOS Version 11.5 (Build 20G23) Quartz PDFContext' });
    const tail = s.slice(s.lastIndexOf('\nxref\n') + 1);
    assert.match(tail, /^xref\n0 \d+\n0000000000 65535 f \n(\d{10} 00000 n \n)+trailer\n/);
    assert.match(tail, /\ntrailer\n<< \/Size \d+ \/Root \d+ 0 R \/Info \d+ 0 R \/ID \[ <([0-9a-f]{32})>\n<\1> \] >>\nstartxref\n\d+\n%%EOF\n$/);
    assert.equal(+/startxref\n(\d+)/.exec(tail)[1], s.lastIndexOf('xref\n0 '));
  });

  test('the file still reads back, in metaset and pdf.js', async () => {
    const out = writeMetadata(FIXTURES.basic.pdf(), { ...quartz, info: { Title: 'T', Creator: 'Pages', Producer: 'macOS Version 15.5 (Build 24F74) Quartz PDFContext' } });
    const meta = readMetadata(out);
    assert.equal(meta.info.Title, 'T');
    assert.equal(meta.info.Creator, 'Pages');
    const r = await pdfjsRead(out);
    assert.deepEqual(r.text, FIXTURES.basic.text);
    assert.equal(r.info.Title, 'T');
  });

  test('without it the layout is unchanged', () => {
    const s = latin1(writeMetadata(FIXTURES.basic.pdf(), { ...resolvePreset('chrome-pdf').write, removeAll: true, info: { Title: 'T' } }));
    assert.match(s, /\d+ 0 obj\n<<\/Title \(T\)>>\nendobj\n/);
    assert.match(s, /0000000000 65535 f\r\n/);
  });
});

// The rest of the file in Quartz's layout: every dictionary and array spaced
// and wrapped at 73 columns like the Info dictionary, rectangles (/MediaBox,
// /Rect, /FontBBox ...) written compactly as "[0 0 612 792]", reals with
// their leading zero ("0.5"). Numbering and write order follow the fresh
// Quartz files on the system (77 from macOS 10.15 to 26.6.1): the first Page
// is 1, Pages is 2, each page's content stream is written just before its
// Page, fonts come after the catalog, and Info is last with the highest
// number. Stream data is copied byte for byte.
describe('Quartz layout for the whole file', () => {
  const content = 'BT /F1 12 Tf 72 720 Td (Hello quartz) Tj ET';
  const source = () => makePdf([{
    objects: [
      [1, '<</Type/Catalog/Pages 2 0 R>>'],
      [2, '<</Type/Pages/Kids[3 0 R]/Count 1>>'],
      [3, '<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Resources<</ProcSet[/PDF/Text]/Font<</F1 5 0 R>>/ExtGState<</GS1 6 0 R>>>>/Contents 4 0 R>>'],
      [4, stream('', content)],
      [5, '<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>'],
      [6, '<</Type/ExtGState/CA 0.5/ca .25/BM[/Normal/Multiply]>>'],
      [7, '<</Producer(Old)>>'],
    ],
    trailer: '/Root 1 0 R /Info 7 0 R',
  }]);
  const write = (opts = {}) => latin1(writeMetadata(source(), { ...resolvePreset('pages-mac').write, info: { Title: 'Q' }, ...opts }));
  const objects = (s) => [...s.matchAll(/(?<=^|\n)(\d+) 0 obj\n([\s\S]*?)\nendobj\n/g)].map((m) => [+m[1], m[2]]);

  test('every object in the spaced, wrapped layout, in Quartz order', () => {
    const s = write();
    assert.deepEqual(objects(s).map(([n, body]) => [n, body.replace(/\nstream\n[\s\S]*$/, '')]), [
      [3, `<< /Length ${content.length} >>`],
      [1, '<< /Type /Page /Parent 2 0 R /Resources << /ProcSet [ /PDF /Text ] /ExtGState\n<< /GS1 4 0 R >> /Font << /F1 5 0 R >> >> /Contents 3 0 R /MediaBox [0 0 612 792]\n>>'],
      [4, '<< /Type /ExtGState /CA 0.5 /ca 0.25 /BM [ /Normal /Multiply ] >>'],
      [2, '<< /Type /Pages /Count 1 /Kids [ 1 0 R ] >>'],
      [6, '<< /Type /Catalog /Pages 2 0 R >>'],
      [5, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'],
      [7, '<< /Title (Q) /Producer (Old) >>'],
    ]);
    assert.match(s, /\/Root 6 0 R \/Info 7 0 R \/ID \[ /);
  });

  test('content stream bytes are untouched', () => {
    const s = write();
    assert.ok(s.includes(`\nstream\n${content}\nendstream\nendobj\n`));
  });

  test('with XMP on, the XMP stream comes just before the catalog', () => {
    const s = write({ xmp: true });
    const list = objects(s);
    const at = list.findIndex(([, body]) => body.startsWith('<< /Type /Catalog'));
    assert.match(list[at - 1][1], /^<< \/Type \/Metadata \/Subtype \/XML \/Length \d+ >>\nstream\n/);
    assert.equal(list[at][1], `<< /Type /Catalog /Pages 2 0 R /Metadata ${list[at - 1][0]} 0 R >>`);
    assert.match(list.at(-1)[1], /^<< \/Title \(Q\)/);
    assert.equal(readMetadata(latin1ToBytes(s)).info.Title, 'Q');
  });

  test('metaset and pdf.js read it, the page text included', async () => {
    const out = writeMetadata(source(), { ...resolvePreset('pages-mac').write, info: { Title: 'Q', Creator: 'Pages' } });
    assert.equal(readMetadata(out).info.Title, 'Q');
    assert.equal(readMetadata(out).pageCount, 1);
    const r = await pdfjsRead(out);
    assert.deepEqual(r.text, ['Hello quartz']);
    assert.equal(r.info.Creator, 'Pages');
    for (const id of Object.keys(FIXTURES)) {
      if (typeof FIXTURES[id].pdf !== 'function' || !FIXTURES[id].text) continue;
      const o = writeMetadata(FIXTURES[id].pdf(), { ...resolvePreset('mac-print').write, info: { Title: 'Q' } });
      assert.deepEqual((await pdfjsRead(o)).text, FIXTURES[id].text, id);
      assert.equal(readMetadata(o).info.Title, 'Q', id);
    }
  });
});

// Info key order on macOS 26, from every fresh Quartz file of 26.x on this
// Mac (57 files): 26.0 and 26.2 write /Producer /CreationDate /ModDate (30
// files), 26.4, 26.5 and 26.6.1 write /CreationDate /Producer /ModDate (23
// files). Only incremental saves ("Quartz PDFContext, AppendMode 1.1") on
// 26.5 still put Producer first. None of them has a Title or Creator, so
// where those two go from 26.4 on is a guess: Title before Producer and
// Creator after it, as in every earlier version.
describe('Quartz Info key order by macOS version', () => {
  test('26.6.x presets: CreationDate first (Title and Creator placed by guess)', () => {
    for (const macos of ['26.6.2|25G83', '26.6.1|25G74']) {
      assert.deepEqual(resolvePreset('pages-mac', { macos }).write.infoOrder, ['CreationDate', 'Title', 'Producer', 'Creator', 'ModDate']);
      assert.deepEqual(resolvePreset('mac-print', { macos }).write.infoOrder, ['CreationDate', 'Title', 'Producer', 'Creator', 'ModDate']);
    }
  });

  test('the Info of a macOS 26.6.1 file, byte for byte', () => {
    // /Library/Developer/DeviceKit/FramebufferMasks/1C896A2B-F0D7-405C-8D0F-66E4B80AD044.pdf
    const w = resolvePreset('pages-mac', { macos: '26.6.1|25G74' }).write;
    const s = latin1(writeMetadata(FIXTURES.basic.pdf(), { ...w, removeAll: true, info: { Producer: 'macOS Version 26.6.1 (Build 25G74) Quartz PDFContext', CreationDate: '2026-08-18T22:26:20Z', ModDate: '2026-08-18T22:26:20Z' } }));
    assert.ok(s.includes("obj\n<< /CreationDate (D:20260818222620Z00'00') /Producer (macOS Version 26.6.1 \\(Build 25G74\\) Quartz PDFContext)\n/ModDate (D:20260818222620Z00'00') >>\nendobj\n"));
  });
});

const latin1ToBytes = (s) => Uint8Array.from(Buffer.from(s, 'latin1'));

// Two pages, keys deliberately out of order in the source. Quartz's key
// orders, as every fresh file on the system has them:
//   Page      /Type /Parent /Resources /Contents /MediaBox /Annots
//   Pages     /Type /Parent /MediaBox /Count /Kids
//   Catalog   /Type /Pages /Version /MarkInfo /StructTreeRoot
//   Resources /ProcSet /ColorSpace /ExtGState /Font
//   Font      /Type /Subtype /BaseFont /FontDescriptor /Encoding /ToUnicode
//             /FirstChar /LastChar /Widths (TrueType and Type1 only)
// Other keys follow in the source's order. Numbering: each page, then its
// content stream(s), its Resources and the objects those name directly (Pages
// is 2, right after the first page); write order: content, Page, Resources,
// the page's other objects, then the Pages tree, catalog, fonts, Info.
// Hex strings in the body are left as they are: no fresh Quartz file here
// has any outside /ID, so there is nothing to copy.
describe('Quartz numbering and key order across pages', () => {
  const one = 'BT /F1 12 Tf 72 720 Td (Page one) Tj ET';
  const two = 'BT /F1 12 Tf 72 720 Td (Page two) Tj ET';
  const source = () => makePdf([{
    objects: [
      [1, '<</Pages 2 0 R/Type/Catalog>>'],
      [2, '<</Kids[3 0 R 7 0 R]/Count 2/Type/Pages/MediaBox[0 0 612 792]>>'],
      [3, '<</Contents 4 0 R/MediaBox[0 0 612 792]/Resources 5 0 R/Parent 2 0 R/Type/Page>>'],
      [4, stream('', one)],
      [5, '<</Font<</F1 6 0 R>>/ExtGState<</GS1 9 0 R>>/ProcSet[/PDF/Text]>>'],
      [6, '<</BaseFont/Helvetica/Encoding/WinAnsiEncoding/Subtype/Type1/Type/Font>>'],
      [7, '<</Type/Page/Parent 2 0 R/Resources<</Font<</F1 6 0 R>>/ProcSet[/PDF/Text]>>/Contents 8 0 R>>'],
      [8, stream('', two)],
      [9, '<</Type/ExtGState/CA 1>>'],
      [10, '<</Producer(Old)/Note<ABCDEF>>>'],
    ],
    trailer: '/Root 1 0 R /Info 10 0 R',
  }]);
  const objects = (s) => [...s.matchAll(/(?<=^|\n)(\d+) 0 obj\n([\s\S]*?)\nendobj\n/g)].map((m) => [+m[1], m[2].replace(/\nstream\n[\s\S]*$/, '')]);

  test('numbers, write order and key order', () => {
    const s = latin1(writeMetadata(source(), { ...resolvePreset('pages-mac').write, info: { Title: 'Q' } }));
    assert.deepEqual(objects(s), [
      [3, `<< /Length ${one.length} >>`],
      [1, '<< /Type /Page /Parent 2 0 R /Resources 4 0 R /Contents 3 0 R /MediaBox [0 0 612 792]\n>>'],
      [4, '<< /ProcSet [ /PDF /Text ] /ExtGState << /GS1 5 0 R >> /Font << /F1 6 0 R\n>> >>'],
      [5, '<< /Type /ExtGState /CA 1 >>'],
      [8, `<< /Length ${two.length} >>`],
      [7, '<< /Type /Page /Parent 2 0 R /Resources << /ProcSet [ /PDF /Text ] /Font <<\n/F1 6 0 R >> >> /Contents 8 0 R >>'],
      [2, '<< /Type /Pages /MediaBox [0 0 612 792] /Count 2 /Kids [ 1 0 R 7 0 R ] >>'],
      [9, '<< /Type /Catalog /Pages 2 0 R >>'],
      [6, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding\n>>'],
      [10, '<< /Title (Q) /Producer (Old) /Note <ABCDEF> >>'],
    ]);
    assert.match(s, /\/Size 11 \/Root 9 0 R \/Info 10 0 R /);
    assert.ok(s.includes(`\nstream\n${one}\nendstream\n`) && s.includes(`\nstream\n${two}\nendstream\n`));
  });

  test('metaset and pdf.js read both pages', async () => {
    const out = writeMetadata(source(), { ...resolvePreset('mac-print').write, info: { Title: 'Q' } });
    assert.equal(readMetadata(out).pageCount, 2);
    assert.equal(readMetadata(out).info.Title, 'Q');
    assert.deepEqual((await pdfjsRead(out)).text, ['Page one', 'Page two']);
  });
});
