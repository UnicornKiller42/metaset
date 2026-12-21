// What a zip writer keeps next to each entry, outside its data: a comment in
// the central directory, and extra fields that can hold the file's times on
// the author's computer and the owner's user and group IDs. None of it may
// reach the new copy, also for entries copied as they are.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import { crc32, readZip, writeZip } from '../src/zip.js';

// files: [{ name, data, comment = '', localExtra = [], centralExtra = [] }]
function zipWith(files) {
  const chunks = [];
  const central = [];
  let offset = 0;
  for (const f of files) {
    const data = Buffer.from(f.data, 'utf8');
    const body = deflateRawSync(data);
    const name = Buffer.from(f.name, 'utf8');
    const lx = Buffer.from(f.localExtra ?? []);
    const cx = Buffer.from(f.centralExtra ?? []);
    const comment = Buffer.from(f.comment ?? '', 'utf8');
    const crc = crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(0x6000, 10);
    lh.writeUInt16LE(0x5a21, 12);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(body.length, 18);
    lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(name.length, 26);
    lh.writeUInt16LE(lx.length, 28);
    const rec = Buffer.concat([lh, name, lx, body]);
    chunks.push(rec);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(0x031e, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(8, 10);
    cd.writeUInt16LE(0x6000, 12);
    cd.writeUInt16LE(0x5a21, 14);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(body.length, 20);
    cd.writeUInt32LE(data.length, 24);
    cd.writeUInt16LE(name.length, 28);
    cd.writeUInt16LE(cx.length, 30);
    cd.writeUInt16LE(comment.length, 32);
    cd.writeUInt32LE(offset, 42);
    central.push(Buffer.concat([cd, name, cx, comment]));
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

test('an entry comment is not copied with the entry', () => {
  const source = zipWith([
    { name: 'word/document.xml', data: '<w:document/>', comment: 'edited by Jane Q Doe on JANES-LAPTOP' },
    { name: 'docProps/core.xml', data: '<cp:coreProperties/>' },
  ]);
  const { entries } = readZip(source);
  assert.equal(new TextDecoder().decode(entries[0].comment), 'edited by Jane Q Doe on JANES-LAPTOP');
  const out = writeZip([{ entry: entries[0] }, { name: 'docProps/core.xml', data: '<cp:coreProperties/>' }], source);
  assert.ok(!Buffer.from(out).includes('Jane Q Doe'), 'the comment is gone');
  const back = readZip(out).entries;
  assert.equal(back[0].comment.length, 0);
  assert.equal(new TextDecoder().decode(back[0].read()), '<w:document/>');
});

// Extra-field blocks: [id, bytes] -> one buffer.
const extra = (...blocks) => Buffer.concat(blocks.map(([id, data]) => {
  const h = Buffer.alloc(4);
  h.writeUInt16LE(id, 0);
  h.writeUInt16LE(data.length, 2);
  return Buffer.concat([h, Buffer.from(data)]);
}));
const ids = (bytes) => {
  const out = [];
  for (let o = 0; o + 4 <= bytes.length; o += 4 + (bytes[o + 2] | (bytes[o + 3] << 8))) out.push(bytes[o] | (bytes[o + 1] << 8));
  return out;
};
const localExtra = (bytes, e) => bytes.subarray(e.localOffset + 30 + (bytes[e.localOffset + 26] | (bytes[e.localOffset + 27] << 8)), e.dataOffset);

test('extra fields with times on the author\'s computer and user and group IDs are left out, others stay', () => {
  const ut = Buffer.alloc(13);
  ut[0] = 7;
  ut.writeUInt32LE(1765000000, 1); // modified
  ut.writeUInt32LE(1765000100, 5); // accessed
  ut.writeUInt32LE(1764000000, 9); // created
  const ux = Buffer.from([1, 4, 0xe8, 0x03, 0, 0, 4, 0x14, 0, 0, 0]); // uid 1000, gid 20
  const ntfs = Buffer.alloc(32);
  ntfs.writeUInt16LE(1, 4);
  ntfs.writeUInt16LE(24, 6);
  const hint = Buffer.from([0x28, 0xa0, 4, 0, 0, 0, 0, 0]); // Office's growth hint: harmless, stays
  const source = zipWith([
    { name: '[Content_Types].xml', data: '<Types/>', localExtra: extra([0x5455, ut], [0x7875, ux], [0xa220, hint]), centralExtra: extra([0x5455, ut.subarray(0, 5)], [0x7875, ux]) },
    { name: 'word/document.xml', data: '<w:document/>', localExtra: extra([0x000a, ntfs]), centralExtra: extra([0x000a, ntfs]) },
    { name: 'docProps/app.xml', data: '<Properties/>', localExtra: extra([0xa220, hint]) },
  ]);
  const { entries } = readZip(source);
  const out = writeZip(entries.map((entry) => ({ entry })), source);
  const back = readZip(out).entries;
  assert.deepEqual(back.map((e) => e.name), ['[Content_Types].xml', 'word/document.xml', 'docProps/app.xml']);
  assert.deepEqual(back.map((e) => ids(localExtra(out, e))), [[0xa220], [], [0xa220]]);
  assert.deepEqual(back.map((e) => ids(e.extra)), [[], [], []]);
  assert.deepEqual(back.map((e) => new TextDecoder().decode(e.read())), ['<Types/>', '<w:document/>', '<Properties/>']);
  // An entry with nothing to leave out is still copied byte for byte.
  assert.deepEqual(out.subarray(back[2].localOffset, back[2].rawEnd), source.subarray(entries[2].localOffset, entries[2].rawEnd));
});
