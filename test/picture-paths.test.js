// A picture can keep the path of the file it was inserted from in its own
// properties: the name, alt text (descr) or title of a DrawingML picture
// (wp:docPr, pic:cNvPr in Word, p:cNvPr in PowerPoint, xdr:cNvPr in an
// Excel drawing), and the o:href, src or o:title of a VML picture
// (v:imagedata; Word writes o:href="file:///C:\Users\...\AppData\Local\Temp\
// msohtmlclip1\..." for a pasted picture). Office for Mac 2011 wrote
// classic Mac paths there. No app shows these unless someone opens the alt
// text, and the path names the author's account and folders. metaset
// reports them with the other local links, and "remove everything" shortens
// them to the file name. Ordinary alt text stays as it is.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata, parseXml } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

const PHOTO = 'C:\\Users\\quinn.marlowe\\Pictures\\Holiday 2026\\beach & dunes.jpg';
const CLIP = 'file:///C:\\Users\\quinn.marlowe\\AppData\\Local\\Temp\\msohtmlclip1\\01\\clip_image001.png';
const MAC = 'Macintosh HD:Users:qmarlowe:Desktop:Ideas:chart.png';
const NAS = '\\\\nas-07\\home\\qmarlowe\\logo.png';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  + ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const WORD_CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const WORD_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
const DOC_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId5" Type="${R}/image" Target="media/image1.png"/></Relationships>`;

// A DrawingML picture with the path in docPr descr and pic:cNvPr name, as
// some apps and converters write it.
const inline = (descr, name, docName = 'Picture 1') => '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/>'
  + `<wp:docPr id="1" name="${esc(docName)}" descr="${esc(descr)}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
  + `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${esc(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill>`
  + '<pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
// A pasted picture in VML, as Word writes it in compatibility mode.
const vml = (href, title) => `<w:r><w:pict><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:72pt;height:72pt"><v:imagedata r:id="rId5" o:title="${esc(title)}" o:href="${esc(href)}"/></v:shape></w:pict></w:r>`;
const wordDoc = (inner) => `${XML}<w:document ${W}><w:body><w:p>${inner}</w:p><w:sectPr/></w:body></w:document>`;
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const docx = (inner) => zip([
  ['[Content_Types].xml', WORD_CT], ['_rels/.rels', WORD_RELS],
  ['word/document.xml', wordDoc(inner)], ['word/_rels/document.xml.rels', DOC_RELS], ['word/media/image1.png', PNG],
]);
const wordBody = () => inline(PHOTO, PHOTO) + vml(CLIP, 'clip_image001');

const P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const slide = (descr, title) => `${XML}<p:sld ${P}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>`
  + `<p:pic><p:nvPicPr><p:cNvPr id="4" name="Picture 3" descr="${esc(descr)}" title="${esc(title)}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill><p:spPr/></p:pic>`
  + '</p:spTree></p:cSld></p:sld>';
const pptx = (descr, title) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`],
  ['ppt/presentation.xml', `${XML}<p:presentation ${P}><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>`],
  ['ppt/_rels/presentation.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId2" Type="${R}/slide" Target="slides/slide1.xml"/></Relationships>`],
  ['ppt/slides/slide1.xml', slide(descr, title)],
]);

const X = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const drawing = (descr) => `${XML}<xdr:wsDr ${X}><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="914400" cy="914400"/>`
  + `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1" descr="${esc(descr)}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`;
const xlsx = (descr) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>`],
  ['xl/drawings/drawing1.xml', drawing(descr)],
]);

describe('paths pictures keep from the file they were inserted from', () => {
  test('readOfficeMetadata reports them with the other local links', () => {
    const links = byType(readOfficeMetadata(docx(wordBody())).warnings)['local-file-links'];
    assert.ok(links, 'the paths are reported');
    assert.equal(links.count, 2, 'the photo path (in docPr descr and pic:cNvPr name) and the VML o:href');
    assert.equal(links.pictures, 2);
    assert.deepEqual(links.parts, ['word/document.xml']);
    assert.ok(links.targets.includes(PHOTO), links.targets.join(' | '));
    assert.ok(links.targets.some((t) => t.includes('msohtmlclip1')), links.targets.join(' | '));
    assert.match(links.message, /^2 pictures keep the paths of the files they were inserted from/);
  });

  test('remove everything shortens them to the file name in Word, PowerPoint and Excel', () => {
    const out = writeOfficeMetadata(docx(wordBody()), {}, { removeAll: true });
    for (const v of ['quinn.marlowe', 'Holiday 2026', 'AppData', 'msohtmlclip1']) assert.ok(!allText(out).includes(v), v);
    const doc = text(out, 'word/document.xml');
    assert.equal(doc, wordDoc(inline('beach & dunes.jpg', 'beach & dunes.jpg') + vml('clip_image001.png', 'clip_image001')));
    assert.doesNotThrow(() => parseXml(doc), 'the part is still well-formed XML');
    assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined);
    const again = writeOfficeMetadata(out, {}, { removeAll: true });
    assert.equal(text(again, 'word/document.xml'), doc, 'a second save has nothing left to do');

    const deck = writeOfficeMetadata(pptx(MAC, NAS), {}, { removeAll: true });
    assert.equal(text(deck, 'ppt/slides/slide1.xml'), slide('chart.png', 'logo.png'));
    assert.ok(!allText(deck).includes('qmarlowe'));

    const book = writeOfficeMetadata(xlsx('/Users/qmarlowe/Documents/Scans/receipt.png'), {}, { removeAll: true });
    assert.equal(text(book, 'xl/drawings/drawing1.xml'), drawing('receipt.png'));
  });

  test('ordinary alt text, names and web addresses stay as they are', () => {
    for (const alt of [
      'Sales Q1: north: south',
      'Users/Month growth by region',
      'A chart. See C:\\Users for details',
      'Photo of the team\nC:\\Users\\quinn.marlowe\\team.jpg',
      'https://example.com/Users/photo.png',
      'file: the scanned form',
      'Note: Users: 40',
    ]) {
      const input = pptx(alt, 'Picture title');
      assert.equal(byType(readOfficeMetadata(input).warnings)['local-file-links'], undefined, alt);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(text(out, 'ppt/slides/slide1.xml'), slide(alt, 'Picture title'), alt);
    }
  });

  test('a plain save keeps the paths as they are', () => {
    const input = docx(wordBody());
    const out = writeOfficeMetadata(input, { core: { title: 'Trip' } }, {});
    assert.equal(text(out, 'word/document.xml'), text(input, 'word/document.xml'));
  });

  test('the note in the app, and what the save removed', async () => {
    const doc = await openFile('trip.docx', docx(wordBody()));
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.match(note.text, /^2 pictures keep the paths of the files they were inserted from on the computer it was made on/);
    const one = await openFile('deck.pptx', pptx(MAC, 'Chart'));
    assert.match(one.hidden.find((n) => n.type === 'local-file-links').text, /^A picture keeps the path of the file it was inserted from on the computer it was made on, such as Macintosh HD:Users:qmarlowe/);
    const after = await openFile('trip.docx', writeOfficeMetadata(docx(wordBody()), {}, { removeAll: true }));
    assert.ok(!after.hidden.some((n) => n.type === 'local-file-links'));
    assert.ok(hiddenGone(doc.hidden, after.hidden).some((g) => /folder paths of linked files/.test(g)), JSON.stringify(hiddenGone(doc.hidden, after.hidden)));
  });

  test('a link and a picture together', () => {
    const rels = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId5" Type="${R}/image" Target="media/image1.png"/>`
      + `<Relationship Id="rId6" Type="${R}/hyperlink" Target="file:///C:/Users/quinn.marlowe/Documents/notes.docx" TargetMode="External"/></Relationships>`;
    const input = zip([
      ['[Content_Types].xml', WORD_CT], ['_rels/.rels', WORD_RELS],
      ['word/document.xml', wordDoc(inline(PHOTO, 'Picture 1'))], ['word/_rels/document.xml.rels', rels], ['word/media/image1.png', PNG],
    ]);
    const links = byType(readOfficeMetadata(input).warnings)['local-file-links'];
    assert.equal(links.count, 2);
    assert.match(links.message, /^1 link points to a file and 1 picture keeps the path of the file it was inserted from/);
  });
});

describe('a picture Word repeats inside mc:AlternateContent', () => {
  // Word writes a newer drawing twice: once in mc:Choice for apps that read
  // it and once in mc:Fallback (VML) for those that do not. It is one
  // picture, so its path is counted once; both copies are shortened.
  const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
  const alt = (path) => `<mc:AlternateContent ${MC}><mc:Choice Requires="wps">${inline(path, 'Picture 1')}</mc:Choice>`
    + `<mc:Fallback>${vml(path, 'Picture 1')}</mc:Fallback></mc:AlternateContent>`;

  test('the note counts the path once', async () => {
    const input = docx(alt(PHOTO));
    const links = byType(readOfficeMetadata(input).warnings)['local-file-links'];
    assert.equal(links.count, 1);
    assert.equal(links.pictures, 1);
    assert.match(links.message, /^1 picture keeps the path of the file it was inserted from/);
    const doc = await openFile('trip.docx', input);
    assert.match(doc.hidden.find((n) => n.type === 'local-file-links').text, /^A picture keeps the path of the file it was inserted from/);
  });

  test('remove everything shortens both copies', () => {
    const out = writeOfficeMetadata(docx(alt(PHOTO)), {}, { removeAll: true });
    assert.equal(text(out, 'word/document.xml'), wordDoc(alt('beach & dunes.jpg')));
    assert.ok(!allText(out).includes('quinn.marlowe'));
  });

  test('two different paths in one part still count as two', () => {
    const links = byType(readOfficeMetadata(docx(alt(PHOTO) + alt(NAS))).warnings)['local-file-links'];
    assert.equal(links.count, 2);
    assert.equal(links.pictures, 2);
  });
});
