// PNG and GIF pictures that are cut short, or a GIF that ends without its
// trailer: browsers and Office show what came, as they do for a JPEG cut
// short in a scan. Once the image data has started, the text, EXIF, XMP and
// comments before the cut are reported and left out, and the cut image data
// stays as it is. A file cut before its image data is still left alone.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { crc32 } from 'node:zlib';
import { pngMetadata, stripPng, gifMetadata, stripGif, fileMetadata } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const L = (s) => Buffer.from(s, 'latin1');
const chunk = (type, body) => {
  const b = L(body);
  const head = Buffer.alloc(8);
  head.writeUInt32BE(b.length, 0);
  head.write(type, 4, 'latin1');
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([head.subarray(4), b])), 0);
  return Buffer.concat([head, b, crc]);
};
const SIG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const IHDR = chunk('IHDR', '\0\0\0\x01\0\0\0\x01\x08\0\0\0\0');
const IDAT = chunk('IDAT', '\x78\x9c\x63\x68\x00\x00\x00\x82\x00\x81');
const BIG_IDAT = chunk('IDAT', `\x78\x9c${'\x63'.repeat(200)}`);
const TEXT = chunk('tEXt', 'Author\0Jane Cut Png');
const LATE_TEXT = chunk('tEXt', 'Comment\0Jane Late Png');

const sub = (s) => {
  const b = L(s);
  const out = [];
  for (let i = 0; i < b.length; i += 255) {
    const c = b.subarray(i, i + 255);
    out.push(Buffer.from([c.length]), c);
  }
  return Buffer.concat([...out, Buffer.from([0])]);
};
const HEAD = L('GIF89a\x01\x00\x01\x00\x80\x00\x00\x00\x00\x00\xff\xff\xff');
const FRAME = L('\x2c\x00\x00\x00\x00\x01\x00\x01\x00\x00\x02\x02\x44\x01\x00');
const COMMENT = Buffer.concat([L('\x21\xfe'), sub('Made by Jane Cut Gif')]);
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));

describe('a PNG cut short in its image data', () => {
  test('the text before the cut is reported and left out; the cut chunk stays', () => {
    const cut = BIG_IDAT.subarray(0, 100);
    const input = new Uint8Array(Buffer.concat([SIG, IHDR, TEXT, IDAT, cut]));
    assert.deepEqual(pngMetadata(input), ['text']);
    assert.deepEqual(fileMetadata(input), ['text']);
    assert.deepEqual(Buffer.from(stripPng(input)), Buffer.concat([SIG, IHDR, IDAT, cut]));
  });

  test('cut in its only image chunk: the text is left out, the chunk stays', () => {
    const cut = BIG_IDAT.subarray(0, 100);
    const input = new Uint8Array(Buffer.concat([SIG, IHDR, TEXT, cut]));
    assert.deepEqual(pngMetadata(input), ['text']);
    assert.deepEqual(Buffer.from(stripPng(input)), Buffer.concat([SIG, IHDR, cut]));
  });

  test('a text chunk cut short after the image data goes too', () => {
    const input = new Uint8Array(Buffer.concat([SIG, IHDR, IDAT, LATE_TEXT.subarray(0, 20)]));
    assert.deepEqual(pngMetadata(input), ['text']);
    assert.deepEqual(Buffer.from(stripPng(input)), Buffer.concat([SIG, IHDR, IDAT]));
  });

  test('cut before the image data, or a clean cut PNG: left alone', () => {
    assert.equal(stripPng(new Uint8Array(Buffer.concat([SIG, IHDR, TEXT, BIG_IDAT.subarray(0, 6)]))), null);
    assert.equal(stripPng(new Uint8Array(Buffer.concat([SIG, IHDR, TEXT]))), null);
    assert.equal(stripPng(new Uint8Array(Buffer.concat([SIG, IHDR, IDAT, BIG_IDAT.subarray(0, 50)]))), null);
  });
});

describe('a GIF without its trailer, or cut short', () => {
  test('no trailer after the last frame: the comment is reported and left out', () => {
    const input = new Uint8Array(Buffer.concat([HEAD, COMMENT, FRAME]));
    assert.deepEqual(gifMetadata(input), ['comment']);
    assert.deepEqual(Buffer.from(stripGif(input)), Buffer.concat([HEAD, FRAME]));
  });

  test('cut in the second frame: the frame stays as it is', () => {
    const input = new Uint8Array(Buffer.concat([HEAD, COMMENT, FRAME, FRAME.subarray(0, 12)]));
    assert.deepEqual(gifMetadata(input), ['comment']);
    assert.deepEqual(Buffer.from(stripGif(input)), Buffer.concat([HEAD, FRAME, FRAME.subarray(0, 12)]));
  });

  test('cut in a comment after a frame: the comment goes', () => {
    const input = new Uint8Array(Buffer.concat([HEAD, FRAME, COMMENT.subarray(0, 12)]));
    assert.deepEqual(gifMetadata(input), ['comment']);
    assert.deepEqual(Buffer.from(stripGif(input)), Buffer.concat([HEAD, FRAME]));
  });

  test('cut before the first frame: left alone', () => {
    const input = new Uint8Array(Buffer.concat([HEAD, COMMENT.subarray(0, 12)]));
    assert.deepEqual(gifMetadata(input), []);
    assert.equal(stripGif(input), null);
  });
});

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="png" ContentType="image/png"/><Default Extension="gif" ContentType="image/gif"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';

describe('in an Office file', () => {
  test('the pictures are reported, and a save leaves their metadata out', () => {
    const input = writeZip([
      { name: '[Content_Types].xml', data: CT },
      { name: '_rels/.rels', data: RELS },
      { name: 'word/document.xml', data: DOC },
      { name: 'word/media/image1.png', data: new Uint8Array(Buffer.concat([SIG, IHDR, TEXT, IDAT, BIG_IDAT.subarray(0, 100)])), method: 8 },
      { name: 'word/media/image2.gif', data: new Uint8Array(Buffer.concat([HEAD, COMMENT, FRAME])), method: 8 },
    ]);
    const w = readOfficeMetadata(input).warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w, 'an image-camera-data warning');
    assert.deepEqual(w.parts, ['word/media/image1.png', 'word/media/image2.gif']);
    const out = writeOfficeMetadata(input, { core: { title: 'Cut' } });
    for (const e of readZip(out).entries) {
      assert.ok(!has(e.read(), 'Jane Cut'), e.name);
    }
    assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
  });
});
