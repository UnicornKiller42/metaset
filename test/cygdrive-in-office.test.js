// Cygwin mounts a Windows drive as /cygdrive/c, and an app run under it
// writes paths such as /cygdrive/c/Users/janesvg/pic.png. In an Office file
// such a path in a picture's properties, a mail merge's data source or a
// document variable names the author's account as much as C:\Users\<name>
// does. It is reported with the other local links, and "remove everything"
// shortens it as patch 44 does: a file keeps its name, a home folder alone
// becomes ".". The note shows the whole path.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { isLocalTarget } from '../src/local-paths.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  + ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';

const PIC = '/cygdrive/c/Users/janesvg/pic.png';
const DATA = '/cygdrive/c/Users/janesvg/data.csv';
const HOME = '/cygdrive/c/Users/janesvg';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8 })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const links = (bytes) => readOfficeMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

const CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>';
const PKG_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
const DOC_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/><Relationship Id="rId5" Type="${R}/image" Target="media/image1.png"/></Relationships>`;
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

// A picture with the path it was inserted from: in DrawingML docPr descr and
// in a VML o:href, as Word writes a linked picture.
const inline = (descr) => '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>'
  + `<wp:docPr id="1" name="Picture 1" descr="${esc(descr)}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
  + '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill>'
  + '<pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const vml = (href) => `<w:r><w:pict><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:72pt;height:72pt"><v:imagedata r:id="rId5" o:title="pic" o:href="${esc(href)}"/></v:shape></w:pict></w:r>`;
const body = (inner) => `${XML}<w:document ${W}><w:body><w:p>${inner}</w:p><w:sectPr/></w:body></w:document>`;
const settings = (inner) => `${XML}<w:settings ${W}><w:zoom w:percent="100"/>${inner}<w:defaultTabStop w:val="708"/></w:settings>`;
const docx = (doc, set = '') => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['word/document.xml', body(doc)], ['word/_rels/document.xml.rels', DOC_RELS], ['word/media/image1.png', PNG],
  ['word/settings.xml', settings(set)],
]);

// A merge from a text file, as in mail-merge.test.js.
const connect = (path) => `Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=${path};Mode=Read;Extended Properties="text;HDR=YES;FMT=Delimited"`;
const merge = (path) => '<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/><w:dataType w:val="textFile"/>'
  + `<w:connectString w:val="${esc(connect(path))}"/><w:query w:val="SELECT * FROM ${esc(path)}"/></w:mailMerge>`;
const docVars = (filed, home) => `<w:docVars><w:docVar w:name="Source" w:val="${esc(filed)}"/><w:docVar w:name="Home" w:val="${esc(home)}"/><w:docVar w:name="Office" w:val="Berlin"/></w:docVars>`;

test('a picture with a Cygwin path is reported and shortened to the file name', async () => {
  const input = docx(inline(PIC) + vml(PIC));
  const w = links(input);
  assert.ok(w, 'the path is reported');
  assert.equal(w.pictures, 1);
  assert.deepEqual(w.targets, [PIC]);
  const doc = await openFile('trip.docx', input);
  assert.match(doc.hidden.find((n) => n.type === 'local-file-links').text, /such as \/cygdrive\/c\/Users\/janesvg\/pic\.png/);
  const out = writeOfficeMetadata(input, {}, { removeAll: true });
  assert.equal(text(out, 'word/document.xml'), body(inline('pic.png') + vml('pic.png')));
  assert.ok(!allText(out).includes('janesvg'));
  assert.equal(links(out), undefined);
});

test('a mail merge data source with a Cygwin path is reported and shortened', async () => {
  const input = docx('<w:r><w:t>Dear friend</w:t></w:r>', merge(DATA));
  const w = links(input);
  assert.ok(w, 'the path is reported');
  assert.equal(w.count, 2, 'the connection string and the query');
  assert.deepEqual(w.targets, [DATA]);
  const doc = await openFile('letter.docx', input);
  assert.match(doc.hidden.find((n) => n.type === 'local-file-links').text, /such as \/cygdrive\/c\/Users\/janesvg\/data\.csv/);
  const out = writeOfficeMetadata(input, {}, { removeAll: true });
  assert.equal(text(out, 'word/settings.xml'), settings(merge('data.csv')));
  assert.ok(!allText(out).includes('janesvg'));
});

test('document variables with a Cygwin file and home folder: the file keeps its name, the folder becomes "."', () => {
  const input = docx('<w:r><w:t>Dear client</w:t></w:r>', docVars(DATA, HOME));
  const w = links(input);
  assert.ok(w, 'the paths are reported');
  assert.equal(w.count, 2);
  assert.ok(w.targets.includes(DATA) && w.targets.includes(HOME), w.targets.join(' | '));
  const out = writeOfficeMetadata(input, {}, { removeAll: true });
  assert.equal(text(out, 'word/settings.xml'), settings(docVars('data.csv', '.')));
  assert.ok(!allText(out).includes('janesvg'));
});

test('web addresses and text that only mention /cygdrive stay as they are', () => {
  for (const v of [
    'https://example.com/cygdrive/c/Users/janesvg/pic.png',
    'example.com/cygdrive/c/Users/janesvg/pic.png',
    'see /cygdrive/c for the scans',
  ]) {
    const pic = docx(inline(v));
    assert.equal(links(pic), undefined, v);
    assert.equal(text(writeOfficeMetadata(pic, {}, { removeAll: true }), 'word/document.xml'), body(inline(v)), v);
    const vars = docx('', docVars(v, 'Berlin'));
    assert.equal(links(vars), undefined, v);
    assert.equal(text(writeOfficeMetadata(vars, {}, { removeAll: true }), 'word/settings.xml'), settings(docVars(v, 'Berlin')), v);
  }
});

test('only a drive letter under /cygdrive is a local path', () => {
  assert.equal(isLocalTarget('/cygdrive/d/projects/pic.png'), true);
  assert.equal(isLocalTarget('/cygdrive/data/pic.png'), false);
  assert.equal(isLocalTarget('/cygdrive/'), false);
});
