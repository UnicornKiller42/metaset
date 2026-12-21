// After a save, two things can still fail: reading the new copy back, and
// searching it for the old values. Both lines used to end in the error's own
// words in parentheses, such as "(Cannot read properties of undefined)".
// They now say what the failure means for the copy and what to do: a copy
// that couldn't be read back is in the downloads but unchecked, so open it
// in its app first; a copy that read back but couldn't be searched has the
// details shown, and only the search for old values elsewhere is missing.
// A file too large to search keeps the error's own line, which says so.
// The file is built here from a few strings.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { writeZip } from '../src/zip.js';
import { checkGone } from '../src/verify.js';
import { openFile, rereadErrorText, searchErrorText } from '../src/ui-formats.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const MIME = 'application/vnd.oasis.opendocument.text';
const META = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS} office:version="1.3"><office:meta><meta:initial-creator>Jane Q Doe</meta:initial-creator></office:meta></office:document-meta>`;
const MANIFEST = `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="${MIME}"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>`;

const odt = () => writeZip([
  { name: 'mimetype', data: MIME, method: 0 },
  { name: 'content.xml', data: `<office:document-content ${NS}/>` },
  { name: 'meta.xml', data: META },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);

const app = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

describe('the lines when a saved copy is not read back or not searched', () => {
  test("a copy that can't be read back: saved, unchecked, open it in its app", async () => {
    const doc = await openFile('letter.odt', odt());
    assert.throws(() => doc.reread(new Uint8Array([80, 75, 3, 4, 1, 2])));
    const line = rereadErrorText();
    assert.match(line, /^The new copy was saved to your downloads, but metaset couldn't open it again, so it can't show what the copy holds or check that the old values are gone\./);
    assert.match(line, /Open the copy in the app it was made with: if it opens, look over its details there before you share it; if it doesn't, delete it and keep the original\.$/);
    assert.doesNotMatch(line, /\(/);
  });

  test('app.js shows that line, with the copy still offered to download again', () => {
    assert.match(app, /after = state\.doc\.reread\(out\);\n {2}\} catch \{\n {4}showResultError\(rereadErrorText\(\), \{ saved: true \}\);/);
  });

  test("a file too large to search keeps the search's own line", async () => {
    let err;
    try {
      checkGone(odt(), ['Jane Q Doe'], { maxTotal: 16, minTotal: 16, perByte: 0, maxPart: 16, headSize: 16 });
    } catch (e) { err = e; }
    assert.equal(err?.name, 'VerifyLimitError');
    const line = searchErrorText(err);
    assert.ok(line.startsWith("The copy was saved with the details shown above, but metaset couldn't search the rest of it for the old values. The saved file unpacks to more than "), line);
    assert.match(line, /too much to search in the browser\. An old value may still be in it somewhere else\. Before you share it, open it in its app and search it for the values you removed\.$/);
  });

  test("any other search error doesn't show the search's words", () => {
    const line = searchErrorText(new TypeError("Cannot read properties of undefined (reading 'length')"));
    assert.equal(line, "The copy was saved with the details shown above, but metaset couldn't search the rest of it for the old values. An old value may still be in it somewhere else. Before you share it, open it in its app and search it for the values you removed.");
  });

  test('app.js shows that line when the search fails', () => {
    assert.match(app, /checked = checkGone\(out, terms, \{\}, report\);\n {2}\} catch \(err\) \{\n {4}v\.className = 'verify';\n {4}v\.replaceChildren\(h\('p', \{ class: 'verdict-line', text: searchErrorText\(err\) \}\)\);/);
  });

  test('no line after a save puts the error message in parentheses', () => {
    assert.doesNotMatch(app, /\(\$\{err\.message\}\)/);
  });
});
