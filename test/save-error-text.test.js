// When the new copy can't be written, the result shows one line. An
// OpenDocument file takes only a whole number as its revision number and
// only a duration or minutes as its editing time; a box with something else
// in it used to show the writer's own words, such as "(revision: not a whole
// number: 7th)". The line now names the box and what it takes. Other errors
// don't show the writer's words either, except a file too large to handle,
// whose line says so. The file is built here from a few strings.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { writeZip, ZipLimitError } from '../src/zip.js';
import { openFile, saveErrorText } from '../src/ui-formats.js';
import * as m from '../src/ui-model.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const MIME = 'application/vnd.oasis.opendocument.text';
const META = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS} office:version="1.3"><office:meta><meta:editing-duration>PT1H2M3S</meta:editing-duration><meta:editing-cycles>7</meta:editing-cycles><meta:initial-creator>Jane Q Doe</meta:initial-creator></office:meta></office:document-meta>`;
const MANIFEST = `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="${MIME}"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>`;

const odt = () => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
  { name: 'meta.xml', data: META },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);

// What the page shows after typing `value` into the box for `key` and
// saving, as app.js's save() does it; null when the copy is written.
async function saveLine(key, value) {
  const doc = await openFile('letter.odt', odt());
  const fields = m.fieldList(doc.kind, doc.values);
  const initial = m.formFromValues(fields, doc.values);
  const form = structuredClone(initial);
  form[key] = value;
  try {
    doc.write(m.changesForSave(fields, initial, form));
  } catch (err) {
    return saveErrorText(err);
  }
  return null;
}

describe('the line when the new copy is not written', () => {
  test('a revision number that is not a whole number names the box', async () => {
    const line = await saveLine('revision', '7th');
    assert.equal(line, "metaset couldn't write the new copy: Revision number takes only a whole number, such as 3. Change it or empty the box, and save again.");
    assert.doesNotMatch(line, /not a whole number: 7th|\(/);
  });

  test('an editing time that is not a duration names the box by its label', async () => {
    const line = await saveLine('editingDuration', '1h30');
    assert.match(line, /^metaset couldn't write the new copy: Time spent editing takes a duration as the file stores it, such as PT1H30M, or a number of minutes, such as 90\./);
    assert.doesNotMatch(line, /editingDuration|1h30/);
  });

  test('what the lines tell the reader to do does write the copy', async () => {
    for (const [key, value] of [['revision', '3'], ['revision', ''], ['editingDuration', 'PT1H30M'], ['editingDuration', '90'], ['editingDuration', '']]) {
      assert.equal(await saveLine(key, value), null, `${key} ${JSON.stringify(value)}`);
    }
  });

  test("a file too large to handle keeps the error's own line", () => {
    const err = new ZipLimitError('A part of this file unpacks to more than 200 MB, more than metaset will hold in memory.');
    assert.equal(saveErrorText(err), "metaset couldn't write the new copy. A part of this file unpacks to more than 200 MB, more than metaset will hold in memory.");
  });

  test("any other error doesn't show the writer's words", () => {
    const line = saveErrorText(new TypeError("Cannot read properties of undefined (reading 'get')"));
    assert.match(line, /^metaset couldn't write the new copy, so nothing was downloaded\./);
    assert.match(line, /save it again, and open that copy here\.$/);
    assert.doesNotMatch(line, /Cannot read|TypeError/);
  });

  test('app.js shows this line when a save fails', () => {
    const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
    assert.match(src, /out = state\.doc\.write\(changes\);\n {2}\} catch \(err\) \{\n {4}showResultError\(saveErrorText\(err\)\);/);
  });
});
