// A link target can carry its separators percent-escaped, as in
// file:///%5C%5Csrv%5Cshare%5Cjdoe%5Cx.xlsx or file:///C%3A%2FUsers%2Fjdoe%2Fx.xlsx.
// The note already shows these decoded; shortening must cut them to the file
// name as well, not keep the server, share and user folder. The file name
// keeps its own escaping, so My%20File.xlsx still resolves.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip, readZip } from '../src/zip.js';
import { writeOfficeMetadata } from '../src/office.js';
import { shortTarget } from '../src/local-paths.js';

test('escaped backslashes shorten to the file name', () => {
  assert.equal(shortTarget('file:///%5C%5Csrv%5Cshare%5Cjdoe%5Cx.xlsx'), 'x.xlsx');
  assert.equal(shortTarget('file:///%5c%5csrv%5cshare%5cjdoe%5cx.xlsx', false), 'x.xlsx');
});

test('escaped slashes and drive colons shorten to the file name', () => {
  assert.equal(shortTarget('file:///C%3A%2FUsers%2Fjdoe%2Fx.xlsx'), 'x.xlsx');
  assert.equal(shortTarget('file:///C%3A/Users/qmarlowe/x.xlsx#Sheet1!A1'), 'x.xlsx#Sheet1!A1');
  assert.equal(shortTarget('file:///Macintosh%20HD%3AUsers%3Ajdoe%3ADesktop%3Alist.xlsx'), 'list.xlsx');
});

test('a name with escaped spaces keeps its escaping', () => {
  assert.equal(shortTarget('file:///C:/Users/jdoe/My%20File.xlsx'), 'My%20File.xlsx');
  assert.equal(shortTarget('file:///%5C%5Csrv%5Cshare%5CMy%20File.xlsx'), 'My%20File.xlsx');
  assert.equal(shortTarget('file:///C:/Users/jdoe/100%25.xlsx'), '100%25.xlsx');
});

test('escaped colons outside a range still shorten to "."', () => {
  assert.equal(shortTarget('file:///Data!%3AProjects%3ABudget.xlsx'), '.');
  assert.equal(shortTarget('file:///C:/x/Book1.xlsx!Sheet1!R1C1%3AR4C4'), 'Book1.xlsx!Sheet1!R1C1%3AR4C4');
});

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';

test('a Word link with escaped backslashes loses its share and folders', () => {
  const doc = writeZip([
    ['[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', `${DECL}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/document.xml', `${DECL}<w:document xmlns:w="${W}" xmlns:r="${REL}"><w:body><w:p><w:hyperlink r:id="rId2"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`],
    ['word/_rels/document.xml.rels', `${DECL}<Relationships xmlns="${RELS}"><Relationship Id="rId2" Type="${REL}/hyperlink" Target="file:///%5C%5Csrv%5Cshare%5Cjdoe%5Cx.xlsx" TargetMode="External"/></Relationships>`],
  ].map(([name, data]) => ({ name, data })));
  const out = writeOfficeMetadata(doc, {}, { shortenLocalLinks: true });
  const rels = Buffer.from(readZip(out).entries.find((e) => e.name === 'word/_rels/document.xml.rels').read()).toString('utf8');
  assert.match(rels, /Target="x\.xlsx"/);
  assert.doesNotMatch(rels, /srv|share|jdoe/);
});
