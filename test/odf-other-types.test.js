// metaset works with OpenDocument text documents, spreadsheets,
// presentations and drawings. Other OpenDocument files (a Base database,
// a chart, a formula, an image, an HTML template, or a type yet to come)
// are refused with a line that says what the file is and what metaset
// takes, instead of opening as a text document and being saved as .odt.
// A master document template (.otm) is a text document like .odm and opens.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { writeZip } from '../src/zip.js';
import { readOdfMetadata } from '../src/odf.js';
import { detectKind, openFile, openErrorText, saveName, UnsupportedError } from '../src/ui-formats.js';

const TYPE = 'application/vnd.oasis.opendocument.';
const META = '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3"><office:meta><meta:initial-creator>Jane Q Doe</meta:initial-creator></office:meta></office:document-meta>';
const manifest = (type) => `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${type}"/>
 <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;
// A package of the given type. mimetype: 'first' (as ODF wants), 'last' or 'none'.
const pkg = (type, mimetype = 'first') => {
  const items = [{ name: 'meta.xml', data: META }, { name: 'META-INF/manifest.xml', data: manifest(type) }];
  const mt = { name: 'mimetype', data: type, method: 0 };
  return writeZip(mimetype === 'first' ? [mt, ...items] : mimetype === 'last' ? [...items, mt] : items);
};
const refusal = async (name, bytes) => {
  const err = await openFile(name, bytes).then(() => null, (e) => e);
  assert.ok(err instanceof UnsupportedError, `${name} opened`);
  return openErrorText(err, bytes.length);
};
const TAKES = /metaset works with OpenDocument text documents, spreadsheets, presentations and drawings \(\.odt, \.ods, \.odp and \.odg\)/;

const OTHERS = [
  ['database', 'odb', 'database (.odb)'],
  ['chart', 'odc', 'chart (.odc)'],
  ['chart-template', 'otc', 'chart template (.otc)'],
  ['formula', 'odf', 'formula (.odf)'],
  ['formula-template', 'otf', 'formula template (.otf)'],
  ['image', 'odi', 'image (.odi)'],
  ['image-template', 'oti', 'image template (.oti)'],
  ['text-web', 'oth', 'HTML template (.oth)'],
];

describe('other OpenDocument files', () => {
  test('are read without a kind', () => {
    assert.equal(readOdfMetadata(pkg(`${TYPE}database`)).kind, null);
  });

  test('are refused, with a line that names what they are', async () => {
    for (const [sub, ext, what] of OTHERS) {
      const bytes = pkg(TYPE + sub);
      assert.equal(detectKind(`Data.${ext}`, bytes), 'odf', ext);
      const line = await refusal(`Data.${ext}`, bytes);
      assert.ok(line.startsWith(`This is an OpenDocument ${what}.`), line);
      assert.match(line, TAKES, ext);
      assert.doesNotMatch(line, /couldn't read|isn't one of those|\bsafe/i, ext);
    }
  });

  test('are refused by their type, whatever they are called', async () => {
    for (const name of ['Data.odt', 'Data.odg', 'Data.zip']) {
      assert.match(await refusal(name, pkg(`${TYPE}database`)), /^This is an OpenDocument database \(\.odb\)\./, name);
    }
  });

  test('a type metaset doesn\'t know is refused all the same', async () => {
    const line = await refusal('Thing.odt', pkg(`${TYPE}hologram`));
    assert.match(line, /^This is a kind of OpenDocument file metaset doesn't work with\./);
    assert.match(line, TAKES);
  });

  test('without a mimetype entry, the manifest says what the file is', async () => {
    assert.match(await refusal('Data.odt', pkg(`${TYPE}database`, 'none')), /database \(\.odb\)/);
    assert.equal((await openFile('Plan.odt', pkg(`${TYPE}graphics`, 'none'))).kind, 'odg');
  });

  test('with the mimetype entry out of place, the ending still leads to the clear line', async () => {
    assert.match(await refusal('Data.odb', pkg(`${TYPE}database`, 'last')), /database \(\.odb\)/);
    assert.match(await refusal('Data.odb', pkg('', 'none')), /^This is an OpenDocument database \(\.odb\)\./);
  });

  test('a master document template (.otm) opens as a text document and keeps its ending', async () => {
    const doc = await openFile('Book.otm', pkg(`${TYPE}text-master-template`));
    assert.equal(doc.kind, 'odt');
    assert.equal(doc.values.creator, 'Jane Q Doe');
    assert.equal(saveName('Book.otm', 'odt'), 'Book.otm');
    assert.equal(saveName('Book.otm', 'ods'), 'Book.ods');
  });

  test('the README says they are refused', () => {
    const readme = readFileSync(new URL('../README.md', import.meta.url), 'utf8');
    assert.match(readme, /other OpenDocument files, such as databases \(\.odb\), charts \(\.odc\) and formulas \(\.odf\)/);
  });
});
