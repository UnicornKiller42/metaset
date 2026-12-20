// Edge cases of four clean-ups, with small files built here: a JPEG in a
// PDF under more than one wrapping filter (or one metaset does not unwrap),
// SVG metadata in CDATA, under a prefix or with UTF-8 names, a print setup
// that is empty, short or cut off, and picture paths that are
// percent-encoded, on a server, under a '#' folder, or in two parts. In
// each case the saved copy loses the personal paths and names, the save does
// not fail, and nothing else changes.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFStream } from '../src/objects.js';
import { svgMetadata, stripSvg, pictureType } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata, parseXml } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { makePdf, pages, stream, findValue } from './helpers.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((e) => e.name === name).read());
const rawPart = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
};
const allBytes = (bytes) => Buffer.concat(readZip(bytes).entries.map((e) => Buffer.from(e.read())));
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

// ---------------------------------------------------------------- wrapped JPEG

const seg = (marker, body) => {
  const b = Buffer.from(body, 'latin1');
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};
const SOI = Buffer.from([0xff, 0xd8]);
const JFIF = seg(0xe0, 'JFIF\0\x01\x01\0\0\x01\0\x01\0\0');
const BODY = Buffer.concat([
  seg(0xdb, `\0${'\x01'.repeat(64)}`), seg(0xc0, '\x08\0\x01\0\x01\x01\x01\x11\0'),
  seg(0xc4, `\x00\x01${'\0'.repeat(15)}\x00`), seg(0xc4, `\x10\x01${'\0'.repeat(15)}\x00`),
  seg(0xda, '\x01\x01\x00\x00\x3f\x00'), Buffer.from([0x3f, 0xff, 0xd9]),
]);
const JPEG_LEAKS = ['Jdoe Exif Camera', 'Jdoe Comment'];
const leaky = Buffer.concat([SOI, JFIF, seg(0xe1, 'Exif\0\0MM\0*\0\0\0\x08\0\0\0\0\0\0Jdoe Exif Camera'), seg(0xfe, 'Shot by Jdoe Comment'), BODY]);
const clean = Buffer.concat([SOI, JFIF, BODY]);
const hex = (b) => Buffer.from(`${Buffer.from(b).toString('hex')}>`, 'latin1');

function imagePdf(dict, data, extra = []) {
  const ps = pages(['Photo page']).map(([n, b]) => {
    if (n === 3) return [n, b.replace('/Resources <<', '/Resources << /XObject << /Im1 50 0 R >>')];
    if (n === 4) return [n, stream('', 'q 10 0 0 10 0 0 cm /Im1 Do Q')];
    return [n, b];
  });
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      [50, stream(`/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 ${dict}`, data)],
      ...extra,
    ],
    trailer: '/Root 1 0 R',
  }]);
}
function imageStream(bytes) {
  const doc = new PDFDocument(bytes);
  for (const n of doc.xref.keys()) {
    const o = doc.getObject(n, 0);
    if (o instanceof PDFStream && o.dict.nameOf('Subtype') === 'Image') return { doc, s: o };
  }
  return null;
}
const filterNames = (doc, s) => {
  const f = doc.resolve(s.dict.get('Filter'));
  return (Array.isArray(f) ? f : [f]).map((x) => doc.resolve(x).name);
};

describe('a JPEG in a PDF under an unusual filter chain', () => {
  test('two wrappers (ASCIIHex over Flate) come off, and the picture stays the same', () => {
    const pdf = imagePdf('/Filter [/ASCIIHexDecode /FlateDecode /DCTDecode]', hex(deflateSync(leaky)));
    const w = readMetadata(pdf).warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w, 'the camera data is reported');
    for (const changes of [{ info: { Author: 'Jdoe Newauthor' } }, { removeAll: true }]) {
      const out = writeMetadata(pdf, changes);
      const { doc, s } = imageStream(out);
      assert.deepEqual(filterNames(doc, s), ['DCTDecode']);
      assert.deepEqual(Buffer.from(s.data), clean);
      for (const v of JPEG_LEAKS) assert.deepEqual(findValue(out, v), [], v);
    }
  });

  test('a /Filter array kept in an object of its own is read through', () => {
    const pdf = imagePdf('/Filter 62 0 R', hex(leaky), [[62, '[/AHx /DCT]']]);
    const { doc, s } = imageStream(writeMetadata(pdf, { removeAll: true }));
    assert.deepEqual(filterNames(doc, s), ['DCTDecode']);
    assert.deepEqual(Buffer.from(s.data), clean);
  });

  test('a chain metaset does not unwrap, or a JPEG filter that is not last, is copied as it is', () => {
    for (const [dict, data] of [
      ['/Filter [/LZWDecode /DCTDecode]', leaky],
      ['/Filter [/DCTDecode /FlateDecode]', deflateSync(leaky)],
      ['/Filter [/Crypt /DCTDecode]', leaky],
    ]) {
      const pdf = imagePdf(dict, data);
      let out;
      assert.doesNotThrow(() => { out = writeMetadata(pdf, { removeAll: true }); }, dict);
      const { s } = imageStream(out);
      assert.deepEqual(Buffer.from(s.data), Buffer.from(data), dict);
      assert.ok(Array.isArray(s.dict.get('Filter')), dict);
    }
  });

  test('wrapped data that does not decode is copied as it is', () => {
    for (const [dict, data] of [
      ['/Filter [/FlateDecode /DCTDecode]', Buffer.from('not flate at all, Jdoe Exif Camera')],
      ['/Filter [/ASCIIHexDecode /DCTDecode]', Buffer.from('zz-not-hex Jdoe Exif Camera>')],
      ['/Filter [/FlateDecode /DCTDecode]', deflateSync(leaky).subarray(0, 20)],
    ]) {
      const pdf = imagePdf(dict, data);
      assert.doesNotThrow(() => readMetadata(pdf), dict);
      const { s } = imageStream(writeMetadata(pdf, { removeAll: true }));
      assert.deepEqual(Buffer.from(s.data), data, dict);
    }
  });
});

// ---------------------------------------------------------------- SVG

const L = (s) => Buffer.from(s, 'latin1');
const U = (s) => new Uint8Array(Buffer.from(s, 'utf8'));
const SVG_NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:sodipodi="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd" xmlns:inkscape="http://www.inkscape.org/namespaces/inkscape"';
const RDF = '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#" xmlns:dc="http://purl.org/dc/elements/1.1/"><rdf:Description rdf:about="">'
  + '<dc:creator><rdf:Seq><rdf:li>Jörg Doeling</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF>';

describe('SVG metadata in unusual shapes', () => {
  test('a </metadata> inside CDATA or a comment in the block does not end it early', () => {
    const svg = U(`<svg ${SVG_NS}><metadata><![CDATA[ Jdoe Cdata </metadata> still inside ]]><!-- </metadata> -->${RDF}</metadata><rect width="1" height="1"/></svg>`);
    assert.deepEqual(svgMetadata(svg), ['SVG metadata']);
    assert.deepEqual(Buffer.from(stripSvg(svg)), Buffer.from(`<svg ${SVG_NS}><rect width="1" height="1"/></svg>`));
  });

  test('namespaced RDF under svg:metadata, with UTF-8 names around it, is cut byte for byte', () => {
    const before = `\ufeff<?xml version="1.0" encoding="UTF-8"?>\n<svg:svg ${SVG_NS} xmlns:svg="http://www.w3.org/2000/svg" sodipodi:docname="Jörg’s logo.svg">`;
    const after = '<svg:title>Café – Jörg’s logo</svg:title><svg:rect width="1" height="1"/></svg:svg>';
    const svg = U(`${before}<svg:metadata id="m">${RDF}</svg:metadata >${after}`);
    assert.equal(pictureType(svg), 'svg');
    assert.deepEqual(svgMetadata(svg).sort(), ['SVG metadata', 'file paths']);
    const out = Buffer.from(stripSvg(svg));
    assert.deepEqual(out, Buffer.from(before.replace(' sodipodi:docname="Jörg’s logo.svg"', '') + after, 'utf8'));
    assert.ok(!out.includes(Buffer.from('Doeling')));
    assert.equal(new TextDecoder('utf-8', { fatal: true }).decode(out).includes('Café'), true, 'still valid UTF-8');
  });

  test('a path attribute mentioned in a comment or inside another value is not cut; one on a nested element is', () => {
    const keep = `<svg ${SVG_NS}><!-- sodipodi:docname="x.svg" --><desc>Exported to C:\\Temp</desc>`;
    const svg = L(`${keep}<sodipodi:namedview id="nv" inkscape:export-filename='\\\\fs01\\home\\jdoe\\out.png'/></svg>`);
    assert.deepEqual(svgMetadata(new Uint8Array(svg)), ['file paths']);
    const out = Buffer.from(stripSvg(new Uint8Array(svg)));
    assert.deepEqual(out, L(`${keep}<sodipodi:namedview id="nv"/></svg>`));
  });

  test('an SVG cut off in the middle of <metadata> is left as it is, without an error', () => {
    const svg = U(`<svg ${SVG_NS}><metadata>${RDF}`);
    assert.deepEqual(svgMetadata(svg), []);
    assert.equal(stripSvg(svg), null);
    assert.deepEqual(svgMetadata(U('<')), []);
    assert.equal(stripSvg(new Uint8Array(0)), null);
  });
});

// ---------------------------------------------------------------- printer settings

const utf16 = (s) => Buffer.from(s, 'utf16le');
const PRINTER = '\\\\print-07\\jdoe-desk';
function devmode(name, priv = utf16('Owner=jdoe\0')) {
  const d = Buffer.alloc(220 + priv.length);
  utf16(name).copy(d, 0);
  d.writeUInt16LE(0x0401, 64);
  d.writeUInt16LE(220, 68);
  d.writeUInt16LE(priv.length, 70);
  d.writeUInt32LE(0x0001_0303, 72);
  d.writeUInt16LE(9, 78);
  priv.copy(d, 220);
  return d;
}
const BIN = 'xl/printerSettings/printerSettings1.bin';
const printerXlsx = (bin) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>`],
  [BIN, bin],
]);
const hasBytes = (bytes, s) => allBytes(bytes).includes(utf16(s)) || allBytes(bytes).includes(Buffer.from(s, 'latin1'));

describe('a print setup that is empty, short or cut off', () => {
  test('an empty or very short part is not reported and is copied byte for byte', () => {
    for (const bin of [Buffer.alloc(0), utf16('\\\\print'), devmode(PRINTER).subarray(0, 71)]) {
      const input = printerXlsx(bin);
      assert.equal(byType(readOfficeMetadata(input).warnings).printer, undefined);
      const out = writeOfficeMetadata(input, { core: { creator: 'J. Doe' } });
      assert.deepEqual(rawPart(out, BIN), rawPart(input, BIN));
    }
  });

  test('a setup whose driver data is cut off still loses the printer name and what is there of that data', () => {
    const whole = devmode(PRINTER);
    const cut = whole.subarray(0, whole.length - 6);
    const input = printerXlsx(cut);
    assert.deepEqual(byType(readOfficeMetadata(input).warnings).printer?.printers, [PRINTER]);
    const out = writeOfficeMetadata(input, {});
    assert.ok(!hasBytes(out, 'print-07'));
    assert.ok(!hasBytes(out, 'Owner=jdoe'));
    const after = part(out, BIN);
    assert.equal(after.length, 220);
    assert.equal(after.readUInt16LE(70), 0);
    assert.deepEqual(after.subarray(64, 220), Buffer.concat([whole.subarray(64, 70), Buffer.alloc(2), whole.subarray(72, 220)]));
  });

  test('a setup whose public part is cut off is copied as it is', () => {
    const input = printerXlsx(devmode(PRINTER).subarray(0, 150));
    assert.equal(byType(readOfficeMetadata(input).warnings).printer, undefined);
    const out = writeOfficeMetadata(input, {});
    assert.deepEqual(rawPart(out, BIN), rawPart(input, BIN));
  });

  test('a name that fills all 32 characters, with no end mark, is blanked too', () => {
    const long = '\\\\print-server-07\\jdoe-desk-0123';
    assert.equal(long.length, 32);
    const input = printerXlsx(devmode(long, Buffer.alloc(0)));
    assert.deepEqual(byType(readOfficeMetadata(input).warnings).printer.printers, [long]);
    const after = part(writeOfficeMetadata(input, {}), BIN);
    assert.ok(after.subarray(0, 64).every((b) => b === 0));
  });
});

// ---------------------------------------------------------------- picture paths

const WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
  + ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const picture = (descr, name = 'Picture 1') => `<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="${esc(name)}" descr="${esc(descr)}"/></wp:inline></w:drawing></w:r>`;
const vmlPicture = (href) => `<w:r><w:pict><v:shape id="_x0000_i1025" type="#_x0000_t75"><v:imagedata r:id="rId5" o:href='${href}'/></v:shape></w:pict></w:r>`;
const wordXml = (root, inner) => `${XML}<w:${root} ${WNS}>${root === 'document' ? '<w:body>' : ''}<w:p>${inner}</w:p>${root === 'document' ? '</w:body>' : ''}</w:${root}>`;
const pictureDocx = (body, header) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', wordXml('document', body)],
  ...(header ? [['word/header1.xml', wordXml('hdr', header)]] : []),
]);
const docText = (bytes, name = 'word/document.xml') => part(bytes, name).toString('utf8');

describe('picture paths in unusual forms', () => {
  const cases = [
    ['a percent-encoded file: URL', 'file:///D:/Work/jdoe/My%20Pictures/beach%20day.png', 'beach%20day.png'],
    ['a percent-encoded Mac path', 'file:///Macintosh%20HD:Users:jdoe:Desktop:chart.png', 'chart.png'],
    ['a file: URL to a server', 'file://fs01/home/jdoe/logo.png', 'logo.png'],
    ['a UNC path', '\\\\fs01\\share\\jdoe\\Scans\\receipt 3.png', 'receipt 3.png'],
    ['forward slashes after a drive letter', 'D:/Work/jdoe/Pictures/team.jpg', 'team.jpg'],
    ['a folder whose name starts with #', 'C:\\Users\\jdoe\\#Scans\\receipt.png', 'receipt.png'],
    ['a # in the file name', '\\\\fs01\\share\\jdoe\\photo #2.png', 'photo #2.png'],
  ];
  for (const [what, path, short] of cases) {
    test(`${what}: reported, then shortened to the file name`, () => {
      const input = pictureDocx(picture(path));
      const links = byType(readOfficeMetadata(input).warnings)['local-file-links'];
      assert.equal(links?.pictures, 1, what);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(docText(out), wordXml('document', picture(short)), what);
      assert.ok(!allBytes(out).includes(Buffer.from('jdoe')), what);
      assert.doesNotThrow(() => parseXml(docText(out)));
    });
  }

  test('a VML o:href in single quotes with backslashes is shortened, and the rest of the tag stays', () => {
    const input = pictureDocx(vmlPicture('file:///C:\\Users\\jdoe\\AppData\\Local\\Temp\\msohtmlclip1\\01\\clip_image002.gif'));
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(docText(out), wordXml('document', vmlPicture('clip_image002.gif').replace("o:href='clip_image002.gif'", 'o:href="clip_image002.gif"')));
  });

  test('the same path in the body and a header counts once per part, and both lose it', () => {
    const PATH = 'C:\\Users\\jdoe\\Pictures\\logo.png';
    const input = pictureDocx(picture(PATH, PATH), picture(PATH));
    const links = byType(readOfficeMetadata(input).warnings)['local-file-links'];
    assert.equal(links.count, 2);
    assert.deepEqual(links.parts.sort(), ['word/document.xml', 'word/header1.xml']);
    assert.deepEqual(links.targets, [PATH]);
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(docText(out), wordXml('document', picture('logo.png', 'logo.png')));
    assert.equal(docText(out, 'word/header1.xml'), wordXml('hdr', picture('logo.png')));
    assert.ok(!allBytes(out).includes(Buffer.from('jdoe')));
  });
});
