// A linked OLE object on a slide (an Excel range pasted as a link) keeps
// its source in the slide's rels: Target="file:///C:\Users\jdoe\Desktop\
// Book1.xlsx!Sheet1!R1C1:R4C4" with TargetMode="External". The part after
// the file name says which sheet and cells the object shows. Shortening the
// link keeps the file name and that range, instead of cutting it to "."
// because of the colon in R1C1:R4C4.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip, readZip } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const LINK = 'file:///C:\\Users\\jdoe\\Desktop\\Book1.xlsx!Sheet1!R1C1:R4C4';

function deck() {
  return writeZip([
    ['[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
      + '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>'],
    ['_rels/.rels', `${DECL}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`],
    ['ppt/presentation.xml', `${DECL}<p:presentation xmlns:p="${P}"/>`],
    ['ppt/slides/slide1.xml', `${DECL}<p:sld xmlns:p="${P}" xmlns:r="${REL}"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Object 3"/></p:nvGraphicFramePr>`
      + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
      + '<p:oleObj name="Worksheet" r:id="rId2" imgW="3048000" imgH="914400" progId="Excel.Sheet.12"><p:link updateAutomatic="1"/></p:oleObj>'
      + '</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>'],
    ['ppt/slides/_rels/slide1.xml.rels', `${DECL}<Relationships xmlns="${RELS}"><Relationship Id="rId2" Type="${REL}/oleObject" Target="${LINK}" TargetMode="External"/></Relationships>`],
  ].map(([name, data]) => ({ name, data })));
}

const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((e) => e.name === name).read()).toString('utf8');

test('a linked object on a slide is reported with its path', () => {
  const w = readOfficeMetadata(deck()).warnings.find((x) => x.type === 'local-file-links');
  assert.deepEqual(w.targets, ['C:\\Users\\jdoe\\Desktop\\Book1.xlsx!Sheet1!R1C1:R4C4']);
});

test('shortening a linked object keeps the file name and the range it shows', () => {
  const out = writeOfficeMetadata(deck(), {}, { shortenLocalLinks: true });
  const rels = part(out, 'ppt/slides/_rels/slide1.xml.rels');
  assert.match(rels, /Target="Book1\.xlsx!Sheet1!R1C1:R4C4"/);
  assert.ok(!/jdoe/.test(rels));
});

test('a drive or a scheme alone still shortens to "."', async () => {
  const { shortTarget } = await import('../src/local-paths.js');
  assert.equal(shortTarget('C:'), '.');
  assert.equal(shortTarget('file:'), '.');
});
