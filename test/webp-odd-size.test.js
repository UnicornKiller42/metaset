// WebP pictures with an odd RIFF size, a last chunk without its pad byte, or a
// few bytes after the last chunk. Encoders and editors write all of these, and
// image viewers show them (libwebp reads what the RIFF size covers and takes
// chunk padding as it comes), so their EXIF and XMP are reported and left out,
// and the saved copy is a valid WebP: the RIFF size matches, every chunk is
// padded to an even length, the VP8X flags say what is left, and the image
// chunk is the same. Files that are clearly broken are still left alone.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { webpMetadata, stripWebp, fileMetadata } from '../src/image-meta.js';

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
// The same file without the pad byte of its last chunk; the RIFF size is the
// file's own (odd) unless size is given.
const unpadded = (chunks, size) => {
  const out = riff(chunks).subarray(0, -1);
  out.writeUInt32LE(size ?? out.length - 8, 4);
  return out;
};
const vp8x = (flags) => chunk('VP8X', `${String.fromCharCode(flags)}\0\0\0\0\0\0\0\0\0`);
const VP8L = chunk('VP8L', '\x2f\0\0\0\x10\x07\x10\x11\x11\x88\x88\xfe\x07\0');
const ODD_VP8L = chunk('VP8L', '\x2f\0\0\0\x10\x07\x10\x11\x11\x88\x88\xfe\x07\0\x05');
const EXIF = chunk('EXIF', `II*\0\x08\0\0\0\x01\0\x3b\x01\x02\0\x16\0\0\0\x1a\0\0\0\0\0\0\0Jane Odd Webp SN 4711\0`);
const XMP = chunk('XMP ', '<x:xmpmeta><dc:creator>Jane Odd Webp Xmp</dc:creator></x:xmpmeta>');
const ODD_XMP = chunk('XMP ', '<x:xmpmeta><dc:creator>Jane Odd Webp Xmp</dc:creator></x:xmpmeta>!');
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));
const u8 = (b) => new Uint8Array(b);

// What a clean copy must be: a valid RIFF with even chunks and the same image.
function assertValid(out, image) {
  const b = Buffer.from(out);
  assert.equal(b.toString('latin1', 0, 4), 'RIFF');
  assert.equal(b.readUInt32LE(4), b.length - 8, 'the RIFF size matches the file');
  assert.equal(b.length % 2, 0);
  let p = 12;
  while (p < b.length) {
    const n = b.readUInt32LE(p + 4);
    p += 8 + n + (n % 2);
  }
  assert.equal(p, b.length, 'the chunks fill the file exactly');
  assert.ok(b.includes(image.subarray(0, 8 + image.readUInt32LE(4))), 'the image chunk is unchanged');
  assert.ok(!has(b, 'Jane Odd'));
  assert.deepEqual(webpMetadata(out), []);
}

describe('a WebP whose RIFF size is odd', () => {
  test('one byte short of the pad byte that is there', () => {
    const whole = riff([vp8x(0x0c), EXIF, XMP, ODD_VP8L]);
    const input = u8(riff([vp8x(0x0c), EXIF, XMP, ODD_VP8L], whole.length - 9));
    assert.deepEqual(webpMetadata(input).sort(), ['EXIF', 'XMP']);
    assert.deepEqual(fileMetadata(input).sort(), ['EXIF', 'XMP']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), ODD_VP8L]));
    assertValid(out, ODD_VP8L);
  });

  test('a picture with nothing to leave out is left alone', () => {
    const whole = riff([vp8x(0), ODD_VP8L]);
    const input = u8(riff([vp8x(0), ODD_VP8L], whole.length - 9));
    assert.deepEqual(webpMetadata(input), []);
    assert.equal(stripWebp(input), null);
  });
});

describe('a WebP whose last chunk has no pad byte', () => {
  test('the image chunk last, the RIFF size the file’s own', () => {
    const input = u8(unpadded([vp8x(0x0c), EXIF, XMP, ODD_VP8L]));
    assert.deepEqual(webpMetadata(input).sort(), ['EXIF', 'XMP']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), ODD_VP8L]), 'the pad byte is put back');
    assertValid(out, ODD_VP8L);
  });

  test('the RIFF size counting the missing pad byte', () => {
    const whole = riff([vp8x(0x08), EXIF, ODD_VP8L]);
    const input = u8(unpadded([vp8x(0x08), EXIF, ODD_VP8L], whole.length - 8));
    assert.deepEqual(webpMetadata(input), ['EXIF']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), ODD_VP8L]));
    assertValid(out, ODD_VP8L);
  });

  test('an XMP chunk last, after the image', () => {
    const input = u8(unpadded([vp8x(0x0c), EXIF, VP8L, ODD_XMP]));
    assert.deepEqual(webpMetadata(input).sort(), ['EXIF', 'XMP']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), VP8L]));
    assertValid(out, VP8L);
  });
});

describe('a WebP with bytes after its last chunk', () => {
  test('after a whole file: reported as appended data and left out', () => {
    const input = u8(Buffer.concat([riff([vp8x(0x04), VP8L, XMP]), L('Jane Odd tail')]));
    assert.deepEqual(webpMetadata(input).sort(), ['XMP', 'appended data']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), VP8L]));
    assertValid(out, VP8L);
  });

  test('after a last chunk without its pad byte and an odd RIFF size', () => {
    const input = u8(Buffer.concat([unpadded([vp8x(0x0c), EXIF, XMP, ODD_VP8L]), L('Jane Odd tail')]));
    assert.ok(webpMetadata(input).includes('EXIF'));
    assert.ok(webpMetadata(input).includes('XMP'));
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), ODD_VP8L]), 'the pad byte is a zero again');
    assertValid(out, ODD_VP8L);
  });

  test('a few zero bytes after an odd RIFF size: the picture is cleaned', () => {
    const whole = riff([vp8x(0x08), EXIF, ODD_VP8L]);
    const input = u8(Buffer.concat([riff([vp8x(0x08), EXIF, ODD_VP8L], whole.length - 9), Buffer.alloc(3)]));
    assert.deepEqual(webpMetadata(input), ['EXIF']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), ODD_VP8L]));
  });
  test('a RIFF size one byte over, then bytes that look like an EXIF chunk', () => {
    const whole = riff([vp8x(0x08), EXIF, VP8L]);
    const input = u8(Buffer.concat([riff([vp8x(0x08), EXIF, VP8L], whole.length - 8 + 1), chunk('EXIF', 'Jane Odd tail')]));
    assert.deepEqual(webpMetadata(input).sort(), ['EXIF', 'appended data']);
    const out = stripWebp(input);
    assert.deepEqual(Buffer.from(out), riff([vp8x(0), VP8L]));
    assertValid(out, VP8L);
  });
});

describe('clearly broken WebP files are still left alone', () => {
  test('a RIFF size larger than the file, cut before the image data', () => {
    const input = u8(riff([vp8x(0x08), EXIF], 5000));
    assert.deepEqual(webpMetadata(input), []);
    assert.equal(stripWebp(input), null);
  });

  test('a RIFF size more than a pad byte short of its chunks', () => {
    const whole = riff([vp8x(0x0c), EXIF, XMP, ODD_VP8L]);
    for (const short of [3, 4, 11]) {
      const input = u8(riff([vp8x(0x0c), EXIF, XMP, ODD_VP8L], whole.length - 8 - short));
      assert.equal(stripWebp(input), null, `${short} bytes short`);
      assert.deepEqual(webpMetadata(input), [], `${short} bytes short`);
    }
  });

  test('a chunk type that is not text', () => {
    const bad = Buffer.from(XMP);
    bad[0] = 0x01;
    const input = u8(unpadded([vp8x(0x0c), EXIF, bad, ODD_VP8L]));
    assert.equal(stripWebp(input), null);
    assert.deepEqual(webpMetadata(input), []);
  });
});
