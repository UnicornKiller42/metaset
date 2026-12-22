// src/verify.js: in an Office file, an old value counts as "in the document
// text" only when it stands in the text of a body part. The same part's
// markup is metadata like any other: the author of a tracked change
// (w:ins w:author) or a picture's alt text (descr) is "still in the file",
// as the README says for anything outside the body's text.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { checkGone } from '../src/verify.js';
import { whereStill } from '../src/ui-formats.js';
import { writeZip } from '../src/zip.js';

const NAME = 'Alice Oldauthor';

const office = (parts, method = 8) => writeZip([
  ['[Content_Types].xml', '<Types/>'],
  ['docProps/core.xml', '<cp:coreProperties><dc:creator>Someone Else</dc:creator></cp:coreProperties>'],
  ...parts,
].map(([name, data]) => ({ name, data, method })));
const check = (bytes) => checkGone(bytes, [NAME])[0];

for (const method of [8, 0]) {
  const how = method ? 'deflated' : 'stored';

  test(`a tracked change's author in word/document.xml is still in the file (${how})`, () => {
    const doc = `<w:document><w:body><w:p><w:ins w:id="1" w:author="${NAME}" w:date="2024-03-01T10:00:00Z"><w:r><w:t>Hello</w:t></w:r></w:ins></w:p></w:body></w:document>`;
    const r = check(office([['word/document.xml', doc]], method));
    assert.notDeepEqual(r.found, []);
    assert.equal(r.where, undefined);
    assert.equal(whereStill([r]), 'still in the file');
  });

  test(`a picture's alt text on a slide is still in the file (${how})`, () => {
    const slide = `<p:sld><p:pic><p:nvPicPr><p:cNvPr id="4" name="Picture 3" descr="Photo by ${NAME}"/></p:nvPicPr></p:pic><a:t>Q3 results</a:t></p:sld>`;
    const r = check(office([['ppt/slides/slide1.xml', slide]], method));
    assert.notDeepEqual(r.found, []);
    assert.equal(r.where, undefined);
  });

  test(`the name in the text and in a tracked change's author is still in the file (${how})`, () => {
    const doc = `<w:document><w:body><w:p><w:ins w:author="${NAME}"><w:r><w:t>Written by ${NAME}</w:t></w:r></w:ins></w:p></w:body></w:document>`;
    const r = check(office([['word/document.xml', doc]], method));
    assert.equal(r.where, undefined);
  });

  test(`the name only in the text of a body part is still document text (${how})`, () => {
    const doc = `<w:document><w:body><w:p w:rsidR="00A1"><w:r><w:t xml:space="preserve">Written by ${NAME}</w:t></w:r></w:p></w:body></w:document>`;
    const r = check(office([['word/document.xml', doc]], method));
    assert.deepEqual(r.where, ['text']);
    assert.equal(whereStill([r]), 'also in the document text');
  });
}
