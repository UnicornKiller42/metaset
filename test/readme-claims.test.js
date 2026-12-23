// An accuracy pass on the README, each claim checked against the code:
// - step 1 left out two refusals: a password-protected Office file is not
//   opened, and an encrypted PDF opens but can't be read or changed;
// - the checkboxes that remove attached files and scripts exist for PDFs
//   only, and the one for the first-page picture for OpenDocument too;
// - only the Word and Excel presets write the dates as the app does;
// - every long XMP list is cut to its first values, not only three;
// - readMetadata gives an encrypted file's xmp as null, not empty;
// - the SVG link paragraph stood under the licence.
// A second pass, after patches 1-37, added what the README left out:
// - a shared workbook's own revision history and personal views keep
//   their names, Remove everything included, and the name fixes reach
//   Word's and Excel's lists of people;
// - an ODF user-defined field keeps its type only for a value in its form;
// - two PDF Info keys that show as one name change together.
// A third pass, after patches 1-55, found the API section naming only two
// of writeMetadata's options, and the summary at the top of src/pdf.js
// leaving out readMetadata's repaired and cutOff.
// A fourth pass found the README and the picture notes saying that a JPEG
// 2000 picture loses its XML, UUID and IPR boxes, while one with a fragment
// table, or with those boxes inside another box, keeps them.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { openErrorText, hiddenNotes } from '../src/ui-formats.js';
import { resolvePreset } from '../src/presets.js';
import { longLists, MAX_LIST_VALUES } from '../src/ui-model.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { encryptedPdf } from './fixtures.js';
import { makePdf, stream, findValue } from './helpers.js';

const readme = readFileSync(new URL('../README.md', import.meta.url), 'utf8');
const step1 = readme.slice(readme.indexOf('## How to use'), readme.indexOf('\n2. ', readme.indexOf('## How to use')));

describe('the README matches the code', () => {
  test('step 1 names the password-protected Office file and the encrypted PDF', () => {
    const ole = new Error('this is an OLE compound file: a password-protected Office file or an old .doc/.xls/.ppt, which metaset does not handle');
    assert.match(openErrorText(ole, 5000), /password-protected/);
    assert.match(step1, /A password-protected Word, Excel or PowerPoint file is refused too\./);
    const meta = readMetadata(encryptedPdf());
    assert.equal(meta.encrypted, true);
    assert.deepEqual(meta.info, {});
    assert.match(step1, /An encrypted PDF[^.]*opens, but metaset can't read or change its details\./);
  });

  test('attached files and scripts can be removed from a PDF only', () => {
    const warnings = [
      { type: 'embedded-files', parts: ['word/embeddings/a.bin'], names: [], ole: 1 },
      { type: 'thumbnail', parts: ['Thumbnails/thumbnail.png'], names: [] },
    ];
    const office = hiddenNotes(warnings, 'docx');
    assert.equal(office.find((n) => n.type === 'embedded-files').fix, undefined);
    assert.equal(hiddenNotes(warnings, 'odt').find((n) => n.type === 'thumbnail').fix.label, 'Remove the picture');
    const pdf = hiddenNotes([{ type: 'embedded-files', count: 1, names: [] }, { type: 'javascript', count: 1 }], 'pdf');
    assert.ok(pdf.every((n) => n.fix));
    assert.match(readme, /remove the attached files and scripts of a PDF \(also those on bookmarks, links, form fields and page actions\), or remove the first-page picture of an Office or OpenDocument file\./);
    assert.doesNotMatch(readme, /or remove attached files, scripts \(in a PDF also/);
  });

  test('only the Word and Excel presets write the dates as the app does', () => {
    assert.equal(resolvePreset('word-m365-win', {}, 'docx').write.officeDates, 'minute');
    assert.equal(resolvePreset('word-m365-win', {}, 'xlsx').write.datesResearched, true);
    assert.equal(resolvePreset('word-m365-win', {}, 'pptx').write.datesResearched, false);
    assert.equal(resolvePreset('libreoffice-writer', {}, 'docx').write.datesResearched, false);
    assert.doesNotMatch(readme, /and writes the dates as that app does/);
    assert.match(readme, /How PowerPoint and LibreOffice write them was not checked/);
  });

  test('any long XMP list is cut, not only History, DocumentAncestors and Ingredients', () => {
    const many = Array.from({ length: MAX_LIST_VALUES + 3 }, (_, i) => `Person ${i}`);
    assert.deepEqual(longLists([['dc:creator', many]]), [{ label: 'dc:creator', count: 3 }]);
    assert.match(readme, /A long XMP list, such as History, DocumentAncestors or Ingredients, is looked for by its first 100 different values/);
  });

  test('an encrypted file gives xmp as null', () => {
    assert.equal(readMetadata(encryptedPdf()).xmp, null);
    assert.match(readme, /`info`, `older` and `warnings` come back empty and `xmp` is `null`/);
  });

  test('the licence section is only the licence', () => {
    const licence = readme.slice(readme.indexOf('## License'));
    assert.equal(licence.trim(), '## License\n\nMIT. pdf.js in `vendor/pdfjs` is Apache-2.0.');
    assert.match(readme, /which is saved without it\. In an SVG picture, a link \(`href` or `xlink:href`\)/);
  });
});

describe('the README after patches 1-37', () => {
  test("a shared workbook's own revision history and personal views have no fix", () => {
    const notes = hiddenNotes([
      { type: 'tracked-change-authors', parts: ['xl/revisions/revisionHeaders.xml'], names: ['Jane Doe'] },
      { type: 'people', parts: ['xl/workbook.xml'], names: ['Jane Doe'] },
    ], 'xlsx');
    assert.ok(notes.every((n) => !n.fix));
    assert.match(readme, /The names in a shared workbook's own revision history and personal views stay, also when you remove everything; a note lists them\./);
    assert.match(readme, /replaces those people's names in the document's list of people \(`word\/people\.xml`\)/);
  });

  test('an ODF user-defined field keeps its type only for a value in its form', () => {
    assert.match(readme, /A user-defined field keeps its type while the new value is written as that type asks, such as `3\.5` for a number[^\n]*?, and becomes text otherwise\./);
  });

  test('two PDF Info keys that show as one name change together', () => {
    const BASE = [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
      [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] >>'],
      [5, '<< /Pr#FCfer (Jane Doe) /Pr#C3#BCfer (John Roe) >>'],
    ];
    const out = writeMetadata(makePdf([{ objects: BASE, trailer: '/Root 1 0 R /Info 5 0 R' }]), { info: { 'Prüfer': null } });
    assert.ok(!Buffer.from(out).toString('latin1').includes('John Roe'));
    assert.match(readme, /Two keys that show as one name, such as `\/Pr#FCfer` and `\/Pr#C3#BCfer`, are changed together/);
  });
});

describe('the README after patches 1-55', () => {
  const BASE = [
    [1, '<< /Type /Catalog /Pages 2 0 R /OpenAction 4 0 R >>'],
    [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
    [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 10 10] >>'],
    [4, '<< /S /JavaScript /JS (app.alert\\(1\\)) >>'],
    [5, '<< /Author (Jane Doe) >>'],
  ];
  const api = readme.slice(readme.indexOf('## PDF core API'), readme.indexOf('## License'));

  test("readMetadata's fields are all named, in the README and in src/pdf.js", () => {
    const keys = Object.keys(readMetadata(makePdf([{ objects: BASE, trailer: '/Root 1 0 R /Info 5 0 R' }])));
    const summary = readFileSync(new URL('../src/pdf.js', import.meta.url), 'utf8').split('\n').find((l) => l.includes('readMetadata(bytes)'));
    for (const k of keys) {
      assert.match(api, new RegExp(`\\b${k}\\b`), k);
      assert.match(summary, new RegExp(`\\b${k}\\b`), k);
    }
  });

  test("writeMetadata's options beyond info and removeAll are named", () => {
    const f = makePdf([{ objects: BASE, trailer: '/Root 1 0 R /Info 5 0 R' }]);
    const latin1 = (o) => Buffer.from(writeMetadata(f, o)).toString('latin1');
    assert.match(latin1({}), /app\.alert/);
    assert.doesNotMatch(latin1({ removeJavaScript: true }), /app\.alert/);
    assert.match(latin1({ pdfVersion: '1.3' }), /^%PDF-1\.3/);
    for (const o of ['pdfVersion', 'xmp', 'xmpIds', 'dateStyle', 'binaryComment', 'infoOrder', 'trailerId', 'syntax',
      'annotationAuthors', 'annotationAuthorName', 'removeEmbeddedFiles', 'removeJavaScript', 'keepNestedXmp', 'keepPieceInfo']) {
      assert.match(api, new RegExp(`\`${o}\``), o);
    }
  });
});

describe('JPEG 2000 data a save keeps', () => {
  const box = (type, body) => {
    const b = Buffer.from(body, 'latin1');
    const n = 8 + b.length;
    return Buffer.concat([Buffer.from([n >>> 24, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff]), Buffer.from(type, 'latin1'), b]);
  };
  const sig = box('jP  ', '\r\n\x87\n');
  const ftyp = box('ftyp', 'jp2 \0\0\0\0jp2 ');
  const jp2h = box('jp2h', 'ihdr-and-colr');
  const code = Buffer.concat([Buffer.from([0, 0, 0, 0]), Buffer.from('jp2c\xff\x4f\xff\x51codestream', 'latin1')]);
  const top = Buffer.concat([sig, ftyp, box('xml ', '<x>Jane Top</x>'), jp2h, code]);
  const ftbl = Buffer.concat([sig, ftyp, box('xml ', '<x>Jane Ftbl</x>'), jp2h, box('ftbl', 'flst'), code]);
  const deep = Buffer.concat([sig, ftyp, jp2h, box('jpch', Buffer.concat([box('jp2h', 'x'), box('xml ', '<x>Jane Deep</x>')]).toString('latin1')), code]);
  const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Default Extension="jp2" ContentType="image/jp2"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
  const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
  const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';
  const docx = (media) => writeZip([
    { name: '[Content_Types].xml', data: CT },
    { name: '_rels/.rels', data: RELS },
    { name: 'word/document.xml', data: DOC },
    ...media.map(([name, data]) => ({ name, data: new Uint8Array(data), method: 8 })),
  ]);
  const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((x) => x.name === name).read());

  test('the README says which JPEG 2000 boxes stay', () => {
    assert.match(readme, /A JPEG 2000 picture is the exception: the XML, UUID and IPR boxes go only when they sit at its top level or in an association box \(`asoc`\), and nothing goes when it has a fragment table \(`ftbl`\)/);
    assert.match(readme, /Such a picture is reported in a note of its own and copied with that data\./);
    assert.match(readme, /Content Credentials of JPEG 2000 images \(except, as in Office files, those inside another box and all of them in an image with a fragment table, which a note names\)/);
  });

  test('in an Office file, only the picture whose boxes go is said to lose them', () => {
    const input = docx([['word/media/image1.jp2', top], ['word/media/image2.jp2', ftbl], ['word/media/image3.jp2', deep]]);
    const { warnings } = readOfficeMetadata(input);
    assert.deepEqual(warnings.find((w) => w.type === 'image-camera-data').parts, ['word/media/image1.jp2']);
    const kept = warnings.find((w) => w.type === 'image-kept-data');
    assert.deepEqual(kept.parts, ['word/media/image2.jp2', 'word/media/image3.jp2']);
    assert.deepEqual(kept.kinds, ['XML']);
    assert.equal(kept.dropped, undefined);
    const note = hiddenNotes(warnings, 'docx').find((n) => n.type === 'image-kept-data');
    assert.equal(note.text, "2 pictures in this document keep camera or editing data, such as XML inside another box of a JPEG 2000 picture, that metaset can't take out without rewriting the picture, so it stays in the new copy. Check them in an image editor before you send the file.");
    assert.ok(!note.dropped);

    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.ok(!part(out, 'word/media/image1.jp2').includes('Jane Top'));
    assert.deepEqual(part(out, 'word/media/image2.jp2'), ftbl);
    assert.deepEqual(part(out, 'word/media/image3.jp2'), deep);
    const again = readOfficeMetadata(out).warnings;
    assert.equal(again.find((w) => w.type === 'image-camera-data'), undefined);
    assert.deepEqual(again.find((w) => w.type === 'image-kept-data').parts, ['word/media/image2.jp2', 'word/media/image3.jp2']);
  });

  test('in a PDF, a JPEG 2000 image with a fragment table is named as kept, not as cleaned', () => {
    const pdf = (jpx) => {
      const f = makePdf([{
        objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
          [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /Im0 50 0 R >> >> /Contents 4 0 R >>'],
          [4, stream('', 'q 100 0 0 100 72 600 cm /Im0 Do Q')],
          [50, stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /JPXDecode', jpx)]],
        trailer: '/Root 1 0 R',
      }]);
      return new Uint8Array(f);
    };
    const kept = readMetadata(pdf(ftbl)).warnings;
    assert.equal(kept.find((w) => w.type === 'image-camera-data'), undefined);
    assert.equal(kept.find((w) => w.type === 'image-kept-data').count, 1);
    assert.match(hiddenNotes(kept, 'pdf').find((n) => n.type === 'image-kept-data').text, /^An image in this PDF keeps camera or editing data, such as XML inside another box of a JPEG 2000 image, that metaset can't take out/);
    assert.ok(findValue(writeMetadata(pdf(ftbl), { removeAll: true }), 'Jane Ftbl').length);

    const gone = readMetadata(pdf(top)).warnings;
    assert.equal(gone.find((w) => w.type === 'image-camera-data').count, 1);
    assert.equal(gone.find((w) => w.type === 'image-kept-data'), undefined);
    assert.deepEqual(findValue(writeMetadata(pdf(top), { removeAll: true }), 'Jane Top'), []);
  });
});
