// PowerPoint (like Word) writes a hyperlink to a file on a network share as
// Target="file:///\\fs01\home\jdoe\Budget.xlsx" in the slide's rels. The
// note on local links shows it as the UNC path \\fs01\home\jdoe\Budget.xlsx,
// not as /\\fs01\..., which is no path anyone would recognise.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip, readZip } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const LINK = 'file:///\\\\fs01\\home\\jdoe\\Budget.xlsx';

function deck() {
  return writeZip([
    ['[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
      + '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>'],
    ['_rels/.rels', `${DECL}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`],
    ['ppt/presentation.xml', `${DECL}<p:presentation xmlns:p="${P}"/>`],
    ['ppt/slides/slide1.xml', `${DECL}<p:sld xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${REL}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1">`
      + '<a:hlinkClick r:id="rId2" action="ppaction://hlinkfile"/></p:cNvPr></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>'],
    ['ppt/slides/_rels/slide1.xml.rels', `${DECL}<Relationships xmlns="${RELS}"><Relationship Id="rId2" Type="${REL}/hyperlink" Target="${LINK}" TargetMode="External"/></Relationships>`],
  ].map(([name, data]) => ({ name, data })));
}

const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((e) => e.name === name).read()).toString('utf8');

test('a slide link to a network share shows as its UNC path', () => {
  const w = readOfficeMetadata(deck()).warnings.find((x) => x.type === 'local-file-links');
  assert.deepEqual(w.targets, ['\\\\fs01\\home\\jdoe\\Budget.xlsx']);
  assert.ok(w.message.includes('(\\\\fs01\\home\\jdoe\\Budget.xlsx)'), w.message);
});

test('the link still shortens to the file name', () => {
  const out = writeOfficeMetadata(deck(), {}, { shortenLocalLinks: true });
  assert.match(part(out, 'ppt/slides/_rels/slide1.xml.rels'), /Target="Budget\.xlsx"/);
});

test('other file: URLs show as before', async () => {
  const { showTarget } = await import('../src/local-paths.js');
  assert.equal(showTarget('file:///C:/Users/jdoe/a.pptx'), 'C:/Users/jdoe/a.pptx');
  assert.equal(showTarget('file:///Users/qmarlowe/a.pptx'), '/Users/qmarlowe/a.pptx');
  assert.equal(showTarget('file://fs01/home/a.pptx'), '\\\\fs01/home/a.pptx');
});
