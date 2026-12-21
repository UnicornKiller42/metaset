// A TIFF picture in Office media whose directories metaset can't walk (more
// than 1024 IFDs, a value that points outside the file, or offset arrays
// that overlap far past the file's size) is neither reported nor cleaned.
// It gets its own note, so a name in it does not stay without a word, and
// every save, Remove everything included, copies it as it is, as it does
// the other pictures it can't read.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { tiffMetadata, stripTiff, isUnreadableTiff, isBigTiff } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { hiddenNotes } from '../src/ui-formats.js';

const NAME = 'Jane Tiff Broken';

// A little-endian classic TIFF: header, the first IFD at 8 with an Artist
// entry and `extra` entries, then the Artist text. more(out, end) can
// add bytes after the text and returns the new end; it may set the next IFD.
function tiff(extra = [], more = null) {
  const out = new Uint8Array(65536);
  const v = new DataView(out.buffer);
  out.set([0x49, 0x49, 42, 0]);
  v.setUint32(4, 8, true);
  const entries = [[315, 2, NAME.length + 1, 0], ...extra];
  const text = 8 + 2 + entries.length * 12 + 4;
  entries[0][3] = text;
  v.setUint16(8, entries.length, true);
  entries.forEach(([tag, type, count, value], i) => {
    const e = 10 + i * 12;
    v.setUint16(e, tag, true);
    v.setUint16(e + 2, type, true);
    v.setUint32(e + 4, count, true);
    v.setUint32(e + 8, value, true);
  });
  out.set(Buffer.from(NAME, 'latin1'), text);
  let end = text + NAME.length + 1;
  if (more) end = more(out, v, end, text - 4);
  return out.slice(0, end);
}

// 1100 empty IFDs after the first one.
const manyIfds = () => tiff([], (out, v, end, next) => {
  v.setUint32(next, end, true);
  for (let i = 0; i < 1100; i++, end += 6) v.setUint32(end + 2, i < 1099 ? end + 6 : 0, true);
  return end;
});
// The EXIF pointer names an offset past the end of the file.
const badValue = () => tiff([[34665, 4, 1, 99999]]);
// Six GPS pointer arrays over the same bytes: more numbers than the file has bytes.
const overlapping = () => tiff(Array.from({ length: 6 }, () => [34853, 4, 30, 0]), (out, v, end) => Math.max(end, 120));

const has = (d, s) => Buffer.from(d).includes(Buffer.from(s, 'latin1'));

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="tif" ContentType="image/tiff"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';
const BIG = new Uint8Array([0x4d, 0x4d, 0, 43, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 16, ...Buffer.from('Jane Tiff Big', 'latin1')]);

function docx(media) {
  const t = { time: 0x6000, date: 0x5a21 };
  return writeZip([
    { name: '[Content_Types].xml', data: CT, ...t },
    { name: '_rels/.rels', data: RELS, ...t },
    { name: 'word/document.xml', data: DOC, ...t },
    ...media.map(([name, data]) => ({ name, data, method: 8, ...t })),
  ]);
}
const raw = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
};

describe('TIFF pictures metaset cannot read', () => {
  const cases = { 'more than 1024 IFDs': manyIfds, 'a value past the end': badValue, 'overlapping offset arrays': overlapping };

  for (const [what, make] of Object.entries(cases)) {
    test(`${what}: not walked, and told apart from a clean TIFF`, () => {
      const d = make();
      assert.ok(has(d, NAME));
      assert.deepEqual(tiffMetadata(d), []);
      assert.equal(stripTiff(d), null);
      assert.ok(isUnreadableTiff(d));
    });
  }

  test('a TIFF that walks, a BigTIFF and other bytes are not unreadable TIFFs', () => {
    const fine = tiff();
    assert.deepEqual(tiffMetadata(fine), ['EXIF']);
    assert.ok(!isUnreadableTiff(fine));
    assert.ok(isBigTiff(BIG) && !isUnreadableTiff(BIG));
    assert.ok(!isUnreadableTiff(new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0, 0, 0, 0])));
    assert.ok(!isUnreadableTiff(null));
  });

  test('readOfficeMetadata notes them, apart from the BigTIFF and the TIFF it cleans', () => {
    const { warnings } = readOfficeMetadata(docx([
      ['word/media/image1.tif', manyIfds()],
      ['word/media/image2.tif', badValue()],
      ['word/media/image3.tif', overlapping()],
      ['word/media/image4.tif', tiff()],
      ['word/media/image5.tif', BIG],
    ]));
    const w = warnings.find((x) => x.type === 'image-unreadable-tiff');
    assert.deepEqual(w.parts, ['word/media/image1.tif', 'word/media/image2.tif', 'word/media/image3.tif']);
    assert.equal(w.count, 3);
    assert.match(w.message, /^3 TIFF pictures could not be read, so any names or camera data in them were kept/);
    assert.deepEqual(warnings.find((x) => x.type === 'image-camera-data').parts, ['word/media/image4.tif']);
    assert.deepEqual(warnings.find((x) => x.type === 'image-bigtiff').parts, ['word/media/image5.tif']);

    const notes = Object.fromEntries(hiddenNotes(warnings).map((n) => [n.type, n.text]));
    assert.equal(notes['image-unreadable-tiff'], "metaset couldn't read 3 TIFF pictures in this document, so any names or camera data in them stay in the new copy. Check them in an image editor before you send the file.");
    assert.equal(notes['image-bigtiff'], "A picture in this document is a BigTIFF, which metaset can't clean, so any names or camera data in it stay in the new copy. Check it in an image editor before you send the file.");
  });

  test('one unreadable TIFF alone gets the note in the singular', () => {
    const { warnings } = readOfficeMetadata(docx([['word/media/image1.tif', badValue()]]));
    assert.deepEqual(warnings.map((x) => x.type), ['image-unreadable-tiff']);
    assert.match(warnings[0].message, /^1 TIFF picture could not be read, so any names or camera data in it were kept; check it/);
    assert.match(hiddenNotes(warnings)[0].text, /^metaset couldn't read a TIFF picture in this document, so any names or camera data in it stay/);
  });

  test('every save, Remove everything included, copies it as it is and still notes it', () => {
    const input = docx([['word/media/image1.tif', badValue()], ['word/media/image2.tif', manyIfds()]]);
    for (const options of [{}, { removeAll: true }, { keepImageMeta: true }]) {
      const out = writeOfficeMetadata(input, {}, options);
      for (const name of ['word/media/image1.tif', 'word/media/image2.tif']) assert.deepEqual(raw(out, name), raw(input, name));
      assert.deepEqual(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-unreadable-tiff').count, 2);
    }
  });
});
