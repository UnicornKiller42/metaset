// TIFF pictures in Office media keep the artist, the software, the document
// and computer names as text tags, XMP (700), IPTC (33723) and Photoshop
// data (34377) as blobs, and EXIF and GPS directories. metaset reports them
// and, without moving any offset, takes those entries out of their
// directories and zeroes their values. The picture, the tags it needs to be
// drawn, Orientation and the EXIF image size stay. A BigTIFF is reported and
// copied as it is.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { tiffMetadata, stripTiff, fileMetadata, stripFile, pictureType, isBigTiff } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const L = (s) => Buffer.from(s, 'latin1');
const SIZE = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 7: 1 };
const PIXELS = [0xff, 0x00, 0x00, 0x00, 0x00, 0xff]; // 2x1 RGB, at offset 8

// A classic TIFF: header, the strip at 8, then each IFD and its values.
// An entry is [tag, type, value]: a string (ASCII, with its NUL), bytes,
// numbers, { ifd: entries } (a pointer) or { ifds: [entries] } (SubIFDs).
function buildTiff(le, chain) {
  const out = new Uint8Array(8192);
  const u16 = (o, v) => out.set(le ? [v & 0xff, v >> 8] : [v >> 8, v & 0xff], o);
  const u32 = (o, v) => out.set(le ? [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, v >>> 24] : [v >>> 24, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff], o);
  out.set(le ? [0x49, 0x49] : [0x4d, 0x4d]);
  u16(2, 42);
  out.set(PIXELS, 8);
  let end = 14;
  const place = (entries) => {
    const at = end;
    const list = [...entries].sort((a, b) => a[0] - b[0]);
    end = at + 2 + list.length * 12 + 4;
    u16(at, list.length);
    list.forEach(([tag, type, v], i) => {
      const e = at + 2 + i * 12;
      let bytes;
      if (typeof v === 'string') bytes = new Uint8Array([...L(v), 0]);
      else if (v instanceof Uint8Array) bytes = v;
      else if (v.ifd || v.ifds) {
        const offs = (v.ifds ?? [v.ifd]).map(place);
        bytes = new Uint8Array(offs.length * 4);
        offs.forEach((o, k) => {
          const t = new Uint8Array(4);
          t.set(le ? [o & 0xff, (o >>> 8) & 0xff, (o >>> 16) & 0xff, o >>> 24] : [o >>> 24, (o >>> 16) & 0xff, (o >>> 8) & 0xff, o & 0xff]);
          bytes.set(t, k * 4);
        });
      } else {
        const w = type === 5 ? 4 : SIZE[type];
        bytes = new Uint8Array(v.length * w);
        v.forEach((n, k) => {
          const b = w === 1 ? [n] : w === 2 ? (le ? [n & 0xff, n >> 8] : [n >> 8, n & 0xff])
            : le ? [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, n >>> 24] : [n >>> 24, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff];
          bytes.set(b, k * w);
        });
      }
      u16(e, tag);
      u16(e + 2, type);
      u32(e + 4, bytes.length / SIZE[type]);
      if (bytes.length <= 4) out.set(bytes, e + 8);
      else {
        u32(e + 8, end);
        out.set(bytes, end);
        end += bytes.length + (bytes.length % 2);
      }
    });
    return at;
  };
  let prev = 4;
  for (const entries of chain) {
    const at = place(entries);
    u32(prev, at);
    const n = (le ? out[at] | (out[at + 1] << 8) : (out[at] << 8) | out[at + 1]);
    prev = at + 2 + n * 12;
  }
  return out.slice(0, end);
}

// The tags a picture needs to be drawn, and Orientation.
const PICTURE = [[256, 3, [2]], [257, 3, [1]], [258, 3, [8, 8, 8]], [259, 3, [1]], [262, 3, [2]], [273, 4, [8]],
  [274, 3, [6]], [277, 3, [3]], [278, 3, [1]], [279, 4, [6]]];
const EXIF = { ifd: [[0x9000, 7, L('0230')], [0xa002, 4, [2]], [0xa003, 4, [1]], [0xa430, 2, 'Jane Tiff Owner'],
  [0x927c, 7, L('Jane Tiff MakerNote')], [0x9003, 2, '2026:01:02 03:04:05']] };
const GPS = { ifd: [[1, 2, 'N'], [2, 5, [52, 1, 31, 1, 7, 1]], [27, 7, L('ASCII\0\0\0Jane Tiff Place')]] };
const LEAKY = [...PICTURE, [269, 2, 'C:/Users/jdoe/Scans/contract.tif'], [270, 2, 'Jane Tiff Description'],
  [305, 2, 'Jane Tiff Scanner 9.1'], [306, 2, '2026:01:02 03:04:05'], [315, 2, 'Jane Tiff Artist'], [316, 2, 'JANE-TIFF-PC'],
  [700, 1, L('<x:xmpmeta><dc:creator>Jane Tiff Xmp</dc:creator></x:xmpmeta>')], [33723, 4, L('\x1c\x02\x50\x00\x0eJane Tiff Iptc\0')],
  [34377, 1, L('8BIM\x04\x04\0\0\0\0\0\x10Jane Tiff Bim\0\0\0')], [34665, 4, EXIF], [34853, 4, GPS]];
const LEAKS = ['C:/Users/jdoe', 'Jane Tiff', 'JANE-TIFF-PC', '2026:01:02'];
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));

// The tags of each IFD in the chain, and of the EXIF IFD.
function tags(d) {
  const le = d[0] === 0x49;
  const u16 = (o) => (le ? d[o] | (d[o + 1] << 8) : (d[o] << 8) | d[o + 1]);
  const u32 = (o) => (le ? (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0 : ((d[o] << 24) | (d[o + 1] << 16) | (d[o + 2] << 8) | d[o + 3]) >>> 0);
  const ifd = (at) => Array.from({ length: u16(at) }, (_, i) => [u16(at + 2 + i * 12), at + 2 + i * 12]);
  const out = [];
  for (let at = u32(4); at; at = u32(at + 2 + u16(at) * 12)) {
    const list = ifd(at);
    const exif = list.find(([t]) => t === 34665);
    out.push({ tags: list.map(([t]) => t), exif: exif ? ifd(u32(exif[1] + 8)).map(([t]) => t) : null });
  }
  return out;
}

describe('TIFF tags', () => {
  for (const le of [true, false]) {
    test(`${le ? 'little' : 'big'}-endian: personal tags go, no offset moves, the picture stays`, () => {
      const input = buildTiff(le, [LEAKY]);
      assert.equal(pictureType(input), 'tiff');
      assert.deepEqual(tiffMetadata(input).sort(), ['EXIF', 'IPTC', 'Photoshop', 'XMP']);
      assert.deepEqual(fileMetadata(input).sort(), ['EXIF', 'IPTC', 'Photoshop', 'XMP']);
      const out = stripTiff(input);
      assert.equal(out.length, input.length);
      for (const v of LEAKS) assert.ok(!has(out, v), v);
      assert.deepEqual([...out.subarray(8, 14)], PIXELS);
      const [page] = tags(out);
      assert.deepEqual(page.tags, [...PICTURE.map(([t]) => t), 34665]);
      assert.deepEqual(page.exif, [0x9000, 0xa002, 0xa003]);
      assert.deepEqual(tiffMetadata(out), []);
      assert.equal(stripTiff(out), null);
      assert.deepEqual(stripFile(input), out);
    });
  }

  test('every page in the chain and in SubIFDs is cleaned', () => {
    const page2 = [...PICTURE, [315, 2, 'Jane Tiff Page Two']];
    const sub = [...PICTURE, [305, 2, 'Jane Tiff Sub Software']];
    const input = buildTiff(true, [[...PICTURE, [330, 4, { ifds: [sub] }]], page2]);
    assert.deepEqual(tiffMetadata(input), ['EXIF']);
    const out = stripTiff(input);
    assert.ok(!has(out, 'Jane Tiff'));
    const pages = tags(out);
    assert.equal(pages.length, 2);
    assert.deepEqual(pages[1].tags, PICTURE.map(([t]) => t));
    assert.deepEqual(tiffMetadata(out), []);
  });

  test('a value that claims the picture bytes does not zero them', () => {
    const input = buildTiff(false, [[...PICTURE, [315, 2, 'Jane Tiff Artist']]]);
    // Point the Artist value at the strip.
    const at = (input[4] << 24) | (input[5] << 16) | (input[6] << 8) | input[7];
    const n = (input[at] << 8) | input[at + 1];
    const e = at + 2 + (n - 1) * 12;
    input.set([0, 0, 0, 6, 0, 0, 0, 8], e + 4);
    const out = stripTiff(input);
    assert.deepEqual([...out.subarray(8, 14)], PIXELS);
    assert.deepEqual(tags(out)[0].tags, PICTURE.map(([t]) => t));
  });

  test('a clean, broken or looping TIFF is left alone', () => {
    const clean = buildTiff(true, [PICTURE]);
    assert.deepEqual(tiffMetadata(clean), []);
    assert.equal(stripTiff(clean), null);
    const cut = buildTiff(true, [LEAKY]).subarray(0, 40);
    assert.deepEqual(tiffMetadata(cut), []);
    assert.equal(stripTiff(cut), null);
    const loop = buildTiff(false, [[...PICTURE, [315, 2, 'Jane Tiff Artist']]]);
    const at = (loop[4] << 24) | (loop[5] << 16) | (loop[6] << 8) | loop[7];
    const next = at + 2 + ((loop[at] << 8) | loop[at + 1]) * 12;
    loop.set(loop.subarray(4, 8), next); // the IFD names itself as the next one
    assert.deepEqual(tiffMetadata(loop), ['EXIF']);
    assert.ok(!has(stripTiff(loop), 'Jane Tiff'));
  });

  test('a BigTIFF is recognised but not cleaned', () => {
    const big = new Uint8Array([0x49, 0x49, 43, 0, 8, 0, 0, 0, 16, 0, 0, 0, 0, 0, 0, 0]);
    assert.equal(pictureType(big), 'tiff');
    assert.ok(isBigTiff(big));
    assert.ok(isBigTiff(new Uint8Array([0x4d, 0x4d, 0, 43, 0, 8, 0, 0])));
    assert.ok(!isBigTiff(buildTiff(true, [PICTURE])));
    assert.deepEqual(tiffMetadata(big), []);
    assert.equal(stripTiff(big), null);
  });
});

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="tif" ContentType="image/tiff"/><Default Extension="tiff" ContentType="image/tiff"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';
const BIG = new Uint8Array([0x4d, 0x4d, 0, 43, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 16, ...L('Jane Tiff Big')]);

function tiffDocx() {
  const t = { time: 0x6000, date: 0x5a21 };
  return writeZip([
    { name: '[Content_Types].xml', data: CT, ...t },
    { name: '_rels/.rels', data: RELS, ...t },
    { name: 'word/document.xml', data: DOC, ...t },
    { name: 'word/media/image1.tif', data: buildTiff(true, [LEAKY]), method: 8, ...t },
    { name: 'word/media/image2.tiff', data: buildTiff(false, [PICTURE]), method: 0, ...t },
    { name: 'word/media/image3.tif', data: BIG, method: 0, ...t },
  ]);
}
const raw = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
};

describe('TIFF in Office media', () => {
  test('readOfficeMetadata reports the TIFF, and notes the BigTIFF it leaves as it is', () => {
    const { warnings } = readOfficeMetadata(tiffDocx());
    const w = warnings.find((x) => x.type === 'image-camera-data');
    assert.deepEqual(w.parts, ['word/media/image1.tif']);
    assert.deepEqual(w.kinds, ['EXIF', 'IPTC', 'Photoshop', 'XMP']);
    const big = warnings.find((x) => x.type === 'image-bigtiff');
    assert.deepEqual(big.parts, ['word/media/image3.tif']);
    assert.match(big.message, /^1 picture is a BigTIFF, which metaset does not clean/);
  });

  test('a save cleans the TIFF in place and copies the others byte for byte', () => {
    const input = tiffDocx();
    for (const options of [{}, { removeAll: true }]) {
      const out = writeOfficeMetadata(input, {}, options);
      const z = readZip(out);
      const cleaned = z.entries.find((e) => e.name === 'word/media/image1.tif').read();
      assert.deepEqual(Buffer.from(cleaned), Buffer.from(stripTiff(buildTiff(true, [LEAKY]))));
      for (const v of LEAKS) assert.ok(!has(cleaned, v), v);
      assert.deepEqual(raw(out, 'word/media/image2.tiff'), raw(input, 'word/media/image2.tiff'));
      assert.deepEqual(raw(out, 'word/media/image3.tif'), raw(input, 'word/media/image3.tif'));
      assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
    }
  });

  test('keepImageMeta copies the TIFF as it is', () => {
    const input = tiffDocx();
    const out = writeOfficeMetadata(input, {}, { keepImageMeta: true });
    assert.deepEqual(raw(out, 'word/media/image1.tif'), raw(input, 'word/media/image1.tif'));
  });
});
