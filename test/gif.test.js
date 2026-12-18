// GIF pictures keep XMP (Photoshop and ExifTool put it in an "XMP DataXMP"
// application extension), Photoshop and IPTC profiles (ImageMagick's
// "MGK8BIM0000" and "MGKIPTC0000") and comment extensions. Office keeps an
// inserted GIF as it is, animated ones in PowerPoint included, so metaset
// reports them in media parts and leaves them out of the new copy. The
// looping and ICC extensions, frame timing and the frames stay.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { gifMetadata, stripGif, fileMetadata, pictureType } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const L = (s) => Buffer.from(s, 'latin1');
// Data cut into sub-blocks of at most 255 bytes, then the empty one.
const sub = (s) => {
  const b = L(s);
  const out = [];
  for (let i = 0; i < b.length; i += 255) {
    const c = b.subarray(i, i + 255);
    out.push(Buffer.from([c.length]), c);
  }
  return Buffer.concat([...out, Buffer.from([0])]);
};
const app = (id, data) => Buffer.concat([L('\x21\xff\x0b'), L(id), sub(data)]);

// A 1x1 GIF89a with a two-colour table, and one frame.
const HEAD = L('GIF89a\x01\x00\x01\x00\x80\x00\x00\x00\x00\x00\xff\xff\xff');
const LOOP = app('NETSCAPE2.0', '\x01\x00\x00');
const ICC = app('ICCRGBG1012', 'fake profile bytes');
const TIMING = L('\x21\xf9\x04\x00\x0a\x00\x00\x00');
const FRAME = L('\x2c\x00\x00\x00\x00\x01\x00\x01\x00\x00\x02\x02\x44\x01\x00');
const END = L('\x3b');

// XMP the way Photoshop writes it: the packet as raw bytes, then a ramp
// (1, 255, 254 ... 1, 0) and the terminator, so a reader walks it as sub-blocks.
const RAMP = Buffer.from([1, ...Array.from({ length: 256 }, (_, i) => 255 - i), 0]);
const XMP = Buffer.concat([L('\x21\xff\x0bXMP DataXMP'),
  L('<x:xmpmeta><dc:creator>Jane Gif Xmp</dc:creator><xmp:CreatorTool>Adobe Photoshop 26.1</xmp:CreatorTool></x:xmpmeta>'), RAMP]);
const COMMENT = Buffer.concat([L('\x21\xfe'), sub(`Made by Jane Gif Comment ${'x'.repeat(300)}`)]);
const BIM = app('MGK8BIM0000', '8BIM\x04\x04\0\0\0\0\0\x14\x1c\x02\x50\0\x0eJane Gif Iptc8');
const IPTC = app('MGKIPTC0000', '\x1c\x02\x5a\0\x0aJane Gif City');

const leakyGif = () => Buffer.concat([HEAD, LOOP, XMP, ICC, COMMENT, BIM, IPTC, TIMING, FRAME, TIMING, FRAME, END]);
const keptGif = () => Buffer.concat([HEAD, LOOP, ICC, TIMING, FRAME, TIMING, FRAME, END]);
const LEAKS = ['Jane Gif Xmp', 'Photoshop 26.1', 'Jane Gif Comment', 'Jane Gif Iptc', 'Jane Gif City'];
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));

describe('GIF extensions', () => {
  test('stripGif drops XMP, Photoshop, IPTC and comments and keeps the rest byte for byte', () => {
    const input = new Uint8Array(leakyGif());
    assert.equal(pictureType(input), 'gif');
    assert.deepEqual(gifMetadata(input).sort(), ['IPTC', 'Photoshop', 'XMP', 'comment']);
    assert.deepEqual(fileMetadata(input).sort(), ['IPTC', 'Photoshop', 'XMP', 'comment']);
    const out = stripGif(input);
    assert.deepEqual(Buffer.from(out), keptGif());
    for (const v of LEAKS) assert.ok(!has(out, v), v);
    assert.deepEqual(gifMetadata(out), []);
    assert.equal(stripGif(out), null);
  });

  test('GIF87a and a global colour table of any size walk too', () => {
    const head = Buffer.concat([L('GIF87a\x01\x00\x01\x00\x87\x00\x00'), Buffer.alloc(768, 0x3b)]);
    const input = new Uint8Array(Buffer.concat([head, COMMENT, FRAME, END]));
    assert.deepEqual(gifMetadata(input), ['comment']);
    assert.deepEqual(Buffer.from(stripGif(input)), Buffer.concat([head, FRAME, END]));
  });

  test('bytes appended after the trailer are reported and left out', () => {
    const input = new Uint8Array(Buffer.concat([keptGif(), L('Jane Gif Appended')]));
    assert.deepEqual(gifMetadata(input), ['appended data']);
    assert.deepEqual(Buffer.from(stripGif(input)), keptGif());
  });

  test('a clean or broken GIF is left alone', () => {
    assert.equal(stripGif(new Uint8Array(keptGif())), null);
    const cut = new Uint8Array(leakyGif().subarray(0, 120));
    assert.deepEqual(gifMetadata(cut), [], 'no trailer');
    assert.equal(stripGif(cut), null);
    const odd = new Uint8Array(Buffer.concat([HEAD, L('\x99'), COMMENT, END]));
    assert.equal(stripGif(odd), null, 'unknown block');
  });
});

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="gif" ContentType="image/gif"/>'
  + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>';
const PRES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>';

function gifPptx() {
  const t = { time: 0x6000, date: 0x5a21 };
  return writeZip([
    { name: '[Content_Types].xml', data: CT, ...t },
    { name: '_rels/.rels', data: RELS, ...t },
    { name: 'ppt/presentation.xml', data: PRES, ...t },
    { name: 'ppt/media/image1.gif', data: new Uint8Array(leakyGif()), method: 8, ...t },
    { name: 'ppt/media/image2.gif', data: new Uint8Array(keptGif()), method: 0, ...t },
  ]);
}
const raw = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
};

describe('GIF in Office media', () => {
  test('readOfficeMetadata reports a GIF that carries XMP or comments', () => {
    const w = readOfficeMetadata(gifPptx()).warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w);
    assert.deepEqual(w.parts, ['ppt/media/image1.gif']);
    assert.deepEqual(w.kinds, ['IPTC', 'Photoshop', 'XMP', 'comment']);
    assert.equal(w.dropped, true);
  });

  test('a save leaves them out; the clean GIF is copied byte for byte', () => {
    const input = gifPptx();
    for (const options of [{}, { removeAll: true }]) {
      const out = writeOfficeMetadata(input, {}, options);
      const z = readZip(out);
      for (const v of LEAKS) for (const e of z.entries) assert.ok(!has(e.read(), v), `${v} in ${e.name}`);
      assert.deepEqual(Buffer.from(z.entries.find((e) => e.name === 'ppt/media/image1.gif').read()), keptGif());
      assert.deepEqual(raw(out, 'ppt/media/image2.gif'), raw(input, 'ppt/media/image2.gif'));
      assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
    }
  });

  test('keepImageMeta copies the GIF as it is', () => {
    const input = gifPptx();
    const out = writeOfficeMetadata(input, {}, { keepImageMeta: true });
    assert.deepEqual(raw(out, 'ppt/media/image1.gif'), raw(input, 'ppt/media/image1.gif'));
  });
});
