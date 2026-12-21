// WebP pictures that are cut short: the end of the last chunk is missing, and
// the RIFF size says more than the file holds (or only the chunk says so).
// Browsers show what came, as they do for a PNG or GIF cut short, so once the
// image data has started the EXIF and XMP before the cut are reported and
// left out, a cut image chunk stays as it is, a cut EXIF or XMP chunk goes,
// and the RIFF size matches what is left. A file cut before its image data
// is still left alone.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { webpMetadata, stripWebp, fileMetadata } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const L = (s) => Buffer.from(s, 'latin1');
const chunk = (type, body) => {
  const b = L(body);
  const head = Buffer.alloc(8);
  head.write(type, 0, 'latin1');
  head.writeUInt32LE(b.length, 4);
  return Buffer.concat([head, b, Buffer.alloc(b.length % 2)]);
};
// The RIFF header for the given chunks; size is what it claims when given.
const riff = (chunks, size) => {
  const body = Buffer.concat([L('WEBP'), ...chunks]);
  const head = Buffer.alloc(8);
  head.write('RIFF', 0, 'latin1');
  head.writeUInt32LE(size ?? body.length, 4);
  return Buffer.concat([head, body]);
};
// A RIFF file whose last chunk is cut to keep bytes; the RIFF size is the
// whole file's, as written before the cut, unless fixed is set.
const cut = (chunks, last, keep, fixed) => {
  const whole = riff([...chunks, last]);
  const out = whole.subarray(0, whole.length - last.length + keep);
  if (fixed) out.writeUInt32LE(out.length - 8, 4);
  return out;
};
const vp8x = (flags) => chunk('VP8X', `${String.fromCharCode(flags)}\0\0\0\0\0\0\0\0\0`);
const VP8L = chunk('VP8L', '\x2f\0\0\0\x10\x07\x10\x11\x11\x88\x88\xfe\x07\0');
const BIG_VP8L = chunk('VP8L', `\x2f\0\0\0\x10${'\x07'.repeat(200)}`);
const EXIF = chunk('EXIF', `II*\0\x08\0\0\0\x01\0\x3b\x01\x02\0\x16\0\0\0\x1a\0\0\0\0\0\0\0Jane Cut Webp SN 4711\0`);
const XMP = chunk('XMP ', '<x:xmpmeta><dc:creator>Jane Cut Webp Xmp</dc:creator></x:xmpmeta>');
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));
const size = (bytes) => Buffer.from(bytes).readUInt32LE(4);

describe('a WebP cut short in its image data', () => {
  test('the EXIF and XMP before the cut are reported and left out; the cut chunk stays', () => {
    const input = new Uint8Array(cut([vp8x(0x0c), EXIF, XMP], BIG_VP8L, 100));
    assert.deepEqual(webpMetadata(input).sort(), ['EXIF', 'XMP']);
    assert.deepEqual(fileMetadata(input).sort(), ['EXIF', 'XMP']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), BIG_VP8L.subarray(0, 100)]));
    assert.equal(size(out), out.length - 8, 'the RIFF size is fixed up');
    assert.deepEqual(webpMetadata(out), []);
  });

  test('the same when the RIFF size was fixed and only the chunk is cut', () => {
    const input = new Uint8Array(cut([vp8x(0x08), EXIF], BIG_VP8L, 101, true));
    assert.deepEqual(webpMetadata(input), ['EXIF']);
    assert.deepEqual(Buffer.from(stripWebp(input)), riff([vp8x(0), BIG_VP8L.subarray(0, 101)]));
  });

  test('a RIFF size larger than the file, with every chunk whole', () => {
    const input = new Uint8Array(riff([vp8x(0x04), VP8L, XMP], 4000));
    assert.deepEqual(webpMetadata(input), ['XMP']);
    assert.deepEqual(Buffer.from(stripWebp(input)), riff([vp8x(0), VP8L]));
  });

  test('an EXIF or XMP chunk cut short after the image data goes too', () => {
    for (const [last, flag] of [[EXIF, 0x08], [XMP, 0x04]]) {
      const input = new Uint8Array(cut([vp8x(flag), VP8L], last, 30));
      assert.equal(webpMetadata(input).length, 1);
      assert.deepEqual(Buffer.from(stripWebp(input)), riff([vp8x(0), VP8L]));
    }
    const header = new Uint8Array(cut([vp8x(0x04), VP8L], XMP, 6));
    assert.deepEqual(Buffer.from(stripWebp(header)), riff([vp8x(0), VP8L]), 'cut in its header');
  });

  test('cut before the image data, or a cut WebP with nothing to leave out: left alone', () => {
    const early = new Uint8Array(cut([vp8x(0x08), EXIF], BIG_VP8L, 6));
    assert.deepEqual(webpMetadata(early), []);
    assert.equal(stripWebp(early), null);
    assert.equal(stripWebp(new Uint8Array(cut([vp8x(0x08)], EXIF, 30))), null);
    assert.equal(stripWebp(new Uint8Array(cut([vp8x(0)], BIG_VP8L, 100))), null);
  });

  test('a RIFF size smaller than its chunks is still left alone', () => {
    const input = new Uint8Array(riff([vp8x(0x08), EXIF, VP8L], 30));
    assert.equal(stripWebp(input), null);
  });
});

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="webp" ContentType="image/webp"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';

describe('in an Office file', () => {
  test('the picture is reported, and a save leaves its metadata out', () => {
    const input = writeZip([
      { name: '[Content_Types].xml', data: CT },
      { name: '_rels/.rels', data: RELS },
      { name: 'word/document.xml', data: DOC },
      { name: 'word/media/image1.webp', data: new Uint8Array(cut([vp8x(0x0c), EXIF, XMP], BIG_VP8L, 100)), method: 8 },
    ]);
    const w = readOfficeMetadata(input).warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w, 'an image-camera-data warning');
    assert.deepEqual(w.parts, ['word/media/image1.webp']);
    const out = writeOfficeMetadata(input, { core: { title: 'Cut' } });
    for (const e of readZip(out).entries) assert.ok(!has(e.read(), 'Jane Cut'), e.name);
    assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
  });
});
