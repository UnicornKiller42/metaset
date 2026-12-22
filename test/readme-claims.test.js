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

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { openErrorText, hiddenNotes } from '../src/ui-formats.js';
import { resolvePreset } from '../src/presets.js';
import { longLists, MAX_LIST_VALUES } from '../src/ui-model.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { encryptedPdf } from './fixtures.js';
import { makePdf } from './helpers.js';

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
