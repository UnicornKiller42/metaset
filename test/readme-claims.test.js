// An accuracy pass on the README, each claim checked against the code:
// - step 1 left out two refusals: a password-protected Office file is not
//   opened, and an encrypted PDF opens but can't be read or changed;
// - the checkboxes that remove attached files and scripts exist for PDFs
//   only, and the one for the first-page picture for OpenDocument too;
// - only the Word and Excel presets write the dates as the app does;
// - every long XMP list is cut to its first values, not only three;
// - readMetadata gives an encrypted file's xmp as null, not empty;
// - the SVG link paragraph stood under the licence.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { openErrorText, hiddenNotes } from '../src/ui-formats.js';
import { resolvePreset } from '../src/presets.js';
import { longLists, MAX_LIST_VALUES } from '../src/ui-model.js';
import { readMetadata } from '../src/pdf.js';
import { encryptedPdf } from './fixtures.js';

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
