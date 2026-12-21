// OpenDocument wants its mimetype entry first, stored, and with no extra
// field in its local header, so the type sits at byte 38 where metaset and
// file-type sniffers look for it. A mimetype entry that breaks this in the
// file opened is written anew in the copy instead of copied as it is.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { crc32, readZip } from '../src/zip.js';
import { writeOdfMetadata } from '../src/odf.js';
import { detectKind } from '../src/ui-formats.js';

const MIME = 'application/vnd.oasis.opendocument.text';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
const META = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS} office:version="1.3"><office:meta><meta:initial-creator>Jane Q Doe</meta:initial-creator></office:meta></office:document-meta>`;
const MANIFEST = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/>
 <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

// Stored entries. files: [{ name, data, localExtra = [], descriptor = false }]
function zipWith(files) {
  const chunks = [];
  const central = [];
  let offset = 0;
  for (const f of files) {
    const data = Buffer.from(f.data, 'utf8');
    const name = Buffer.from(f.name, 'utf8');
    const lx = Buffer.from(f.localExtra ?? []);
    const crc = crc32(data);
    const flags = f.descriptor ? 0x08 : 0;
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(10, 4);
    lh.writeUInt16LE(flags, 6);
    lh.writeUInt32LE(f.descriptor ? 0 : crc, 14);
    lh.writeUInt32LE(f.descriptor ? 0 : data.length, 18);
    lh.writeUInt32LE(f.descriptor ? 0 : data.length, 22);
    lh.writeUInt16LE(name.length, 26);
    lh.writeUInt16LE(lx.length, 28);
    const parts = [lh, name, lx, data];
    if (f.descriptor) {
      const d = Buffer.alloc(16);
      d.writeUInt32LE(0x08074b50, 0);
      d.writeUInt32LE(crc, 4);
      d.writeUInt32LE(data.length, 8);
      d.writeUInt32LE(data.length, 12);
      parts.push(d);
    }
    const rec = Buffer.concat(parts);
    chunks.push(rec);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(10, 6);
    cd.writeUInt16LE(flags, 8);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(data.length, 20);
    cd.writeUInt32LE(data.length, 24);
    cd.writeUInt16LE(name.length, 28);
    cd.writeUInt32LE(offset, 42);
    central.push(Buffer.concat([cd, name]));
    offset += rec.length;
  }
  const cdBuf = Buffer.concat(central);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...chunks, cdBuf, eocd]));
}

const odt = (mimetype) => zipWith([
  { name: 'mimetype', data: MIME, ...mimetype },
  { name: 'meta.xml', data: META },
  { name: 'META-INF/manifest.xml', data: MANIFEST },
]);

const assertPlainMimetype = (out) => {
  const e = readZip(out).entries[0];
  assert.equal(e.name, 'mimetype');
  assert.equal(e.method, 0);
  assert.equal(e.flags & 0x08, 0, 'no data descriptor');
  assert.equal(e.dataOffset, 38, 'no extra field in the local header');
  assert.equal(new TextDecoder().decode(out.subarray(38, 38 + MIME.length)), MIME);
  assert.equal(detectKind('copy', out), 'odf', 'found by its first bytes');
};

test('a mimetype entry with an extra field in its local header only is written anew', () => {
  // The 0xCAFE marker Java's jar tool puts on the first entry.
  const out = writeOdfMetadata(odt({ localExtra: [0xfe, 0xca, 0, 0] }), { title: 'New' });
  assertPlainMimetype(out);
});

test('a mimetype entry with a data descriptor is written anew', () => {
  const out = writeOdfMetadata(odt({ descriptor: true }), { title: 'New' });
  assertPlainMimetype(out);
});

test('a plain mimetype entry is still copied byte for byte', () => {
  const src = odt({});
  const out = writeOdfMetadata(src, { title: 'New' });
  assertPlainMimetype(out);
  assert.deepEqual(out.subarray(0, 38 + MIME.length), src.subarray(0, 38 + MIME.length));
});
