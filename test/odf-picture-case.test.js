// OpenDocument part names are case-sensitive: Pictures/Photo.png and
// Pictures/photo.png are two pictures. Cleaning one must not put its bytes
// in place of the other.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip, crc32 } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';
const META = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS} office:version="1.3"><office:meta><meta:initial-creator>Jane Q Doe</meta:initial-creator></office:meta></office:document-meta>`;
const CONTENT = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.3"><office:body><office:text><text:p>Hi</text:p></office:text></office:body></office:document-content>`;
const MANIFEST = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/>
 <manifest:file-entry manifest:full-path="Pictures/Photo.png" manifest:media-type="image/png"/>
 <manifest:file-entry manifest:full-path="Pictures/photo.png" manifest:media-type="image/png"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

// A 1x1 PNG whose pixel is `grey`, with a tEXt chunk naming `author` when given.
function png(grey, author) {
  const chunk = (type, data) => {
    const body = new Uint8Array([...Buffer.from(type, 'latin1'), ...data]);
    const out = new Uint8Array(12 + data.length);
    new DataView(out.buffer).setUint32(0, data.length);
    out.set(body, 4);
    new DataView(out.buffer).setUint32(8 + data.length, crc32(body));
    return out;
  };
  const ihdr = new Uint8Array(13);
  new DataView(ihdr.buffer).setUint32(0, 1);
  new DataView(ihdr.buffer).setUint32(4, 1);
  ihdr.set([8, 0, 0, 0, 0], 8);
  const parts = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr)];
  if (author) parts.push(chunk('tEXt', Buffer.from(`Author\0${author}`, 'latin1')));
  parts.push(chunk('IDAT', new Uint8Array([0x78, 0x01, 0x01, 0x02, 0x00, 0xfd, 0xff, 0x00, grey, 0x00, grey, 0x00, grey])), chunk('IEND', new Uint8Array(0)));
  return new Uint8Array(Buffer.concat(parts));
}

const picture = (bytes, name) => readZip(bytes).entries.find((e) => e.name === name).read();

for (const order of [['Photo', 'photo'], ['photo', 'Photo']]) {
  test(`two pictures whose names differ only in case each keep their own picture (${order.join(' before ')})`, () => {
    const pics = { Photo: png(0x10, 'Jane Q Doe'), photo: png(0xf0) };
    const file = writeZip([
      { name: 'mimetype', data: MIME, method: 0 },
      { name: 'content.xml', data: CONTENT },
      { name: 'meta.xml', data: META },
      ...order.map((n) => ({ name: `Pictures/${n}.png`, data: pics[n], method: 0 })),
      { name: 'META-INF/manifest.xml', data: MANIFEST },
    ]);
    assert.deepEqual(readOdfMetadata(file).warnings.find((w) => w.type === 'image-camera-data')?.parts, ['Pictures/Photo.png']);
    const out = writeOdfMetadata(file, {});
    assert.deepEqual(picture(out, 'Pictures/photo.png'), pics.photo);
    const cleaned = picture(out, 'Pictures/Photo.png');
    assert.ok(!Buffer.from(cleaned).includes('Jane Q Doe'));
    assert.equal(cleaned.length, pics.Photo.length - (12 + 'Author\0Jane Q Doe'.length));
  });
}
