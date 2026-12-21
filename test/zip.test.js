// The ZIP layer: CRC-32, the fixed-Huffman deflater, reading archives made
// by other writers (data descriptors, ZIP64, UTF-8 names, prepended bytes)
// and writing archives that unzip and Python accept, with untouched entries
// copied byte for byte.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync, inflateRawSync } from 'node:zlib';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, writeFileSync, readFileSync, rmSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { crc32, deflateRaw, readZip, writeZip } from '../src/zip.js';
import { inflate } from '../src/inflate.js';

const enc = new TextEncoder();
const dec = new TextDecoder();

// An independent ZIP builder (node:zlib for deflate), so reader bugs and
// writer bugs do not cancel out.
// files: [{ name, data, method = 8, descriptor = false, descriptorSig = true, utf8Flag }]
export function buildZip(files, { prefix = new Uint8Array(0), comment = '' } = {}) {
  const chunks = [Buffer.from(prefix)];
  let offset = prefix.length;
  const central = [];
  for (const f of files) {
    const data = typeof f.data === 'string' ? Buffer.from(f.data, 'utf8') : Buffer.from(f.data);
    const name = Buffer.from(f.name, 'utf8');
    const method = f.method ?? 8;
    const body = method === 8 ? deflateRawSync(data) : data;
    const crc = crc32Ref(data);
    const flags = (f.descriptor ? 0x08 : 0) | (f.utf8Flag ?? /[^\x00-\x7f]/.test(f.name) ? 0x800 : 0);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(flags, 6);
    lh.writeUInt16LE(method, 8);
    lh.writeUInt16LE(0x6000, 10);
    lh.writeUInt16LE(0x5a21, 12);
    lh.writeUInt32LE(f.descriptor ? 0 : crc, 14);
    lh.writeUInt32LE(f.descriptor ? 0 : body.length, 18);
    lh.writeUInt32LE(f.descriptor ? 0 : data.length, 22);
    lh.writeUInt16LE(name.length, 26);
    lh.writeUInt16LE(0, 28);
    const parts = [lh, name, body];
    if (f.descriptor) {
      const sig = f.descriptorSig ?? true;
      const d = Buffer.alloc(sig ? 16 : 12);
      let p = 0;
      if (sig) d.writeUInt32LE(0x08074b50, (p += 4) - 4);
      d.writeUInt32LE(crc, p);
      d.writeUInt32LE(body.length, p + 4);
      d.writeUInt32LE(data.length, p + 8);
      parts.push(d);
    }
    const rec = Buffer.concat(parts);
    chunks.push(rec);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(0x031e, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(flags, 8);
    cd.writeUInt16LE(method, 10);
    cd.writeUInt16LE(0x6000, 12);
    cd.writeUInt16LE(0x5a21, 14);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(body.length, 20);
    cd.writeUInt32LE(data.length, 24);
    cd.writeUInt16LE(name.length, 28);
    cd.writeUInt32LE(offset - prefix.length, 42); // relative to the archive start, like an unadjusted SFX
    central.push(Buffer.concat([cd, name]));
    offset += rec.length;
  }
  const cdBuf = Buffer.concat(central);
  const c = Buffer.from(comment, 'utf8');
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset - prefix.length, 16);
  eocd.writeUInt16LE(c.length, 20);
  return new Uint8Array(Buffer.concat([...chunks, cdBuf, eocd, c]));
}

function crc32Ref(buf) {
  let c = ~0;
  for (const b of buf) {
    c ^= b;
    for (let k = 0; k < 8; k++) c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
  }
  return ~c >>> 0;
}

const have = (cmd) => {
  try {
    execFileSync('/bin/sh', ['-c', `command -v ${cmd}`], { stdio: 'pipe' });
    return true;
  } catch {
    return false;
  }
};
export const HAVE_UNZIP = have('unzip');
export const HAVE_PYTHON = have('python3');

// Check an archive with `unzip -t` and Python's zipfile.testzip().
export function assertValidZip(bytes, t, { unzip = true } = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'metaset-zip-'));
  const file = join(dir, 'out.zip');
  try {
    writeFileSync(file, bytes);
    if (HAVE_UNZIP && unzip) {
      const out = execFileSync('unzip', ['-t', file], { encoding: 'utf8' });
      assert.match(out, /No errors detected/);
    } else if (!HAVE_UNZIP) t?.diagnostic("unzip missing: skipped unzip -t");
    if (HAVE_PYTHON) {
      execFileSync('python3', ['-I', '-c', 'import sys, zipfile\nz = zipfile.ZipFile(sys.argv[1])\nbad = z.testzip()\nsys.exit("bad entry: %s" % bad if bad else 0)', file], { stdio: 'pipe' });
    } else t?.diagnostic('python3 missing: skipped zipfile.testzip');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

const rawRecord = (bytes, e) => bytes.subarray(e.localOffset, e.rawEnd);

describe('crc32', () => {
  test('standard check value', () => {
    assert.equal(crc32(enc.encode('123456789')), 0xcbf43926);
    assert.equal(crc32(new Uint8Array(0)), 0);
  });
  test('matches a reference on random data', () => {
    const b = new Uint8Array(5000).map((_, i) => (i * 7919 + (i >> 3)) & 0xff);
    assert.equal(crc32(b), crc32Ref(b));
  });
});

describe('deflateRaw', () => {
  const samples = {
    empty: new Uint8Array(0),
    one: enc.encode('x'),
    xml: enc.encode('<?xml version="1.0"?><cp:coreProperties>' + '<dc:creator>Jürgen Müller</dc:creator>'.repeat(200) + '</cp:coreProperties>'),
    runs: new Uint8Array(100000).fill(65),
    noise: new Uint8Array(40000).map((_, i) => (Math.sin(i) * 10000) & 0xff),
    long: enc.encode('abcdefghij'.repeat(10000) + 'tail'),
  };
  for (const [name, data] of Object.entries(samples)) {
    test(`round trip: ${name}`, () => {
      const d = deflateRaw(data);
      assert.deepEqual(new Uint8Array(inflateRawSync(d)), data, 'node:zlib');
      const z = new Uint8Array(d.length + 2);
      z.set([0x78, 0x01]);
      z.set(d, 2);
      assert.deepEqual(data.length ? inflate(z) : new Uint8Array(0), data, 'src/inflate.js');
    });
  }
  test('compresses repetitive XML', () => {
    assert.ok(deflateRaw(samples.xml).length < samples.xml.length / 5);
  });
});

describe('readZip', () => {
  test('stored, deflated, data descriptors with and without signature, UTF-8 names', () => {
    const zip = buildZip([
      { name: '[Content_Types].xml', data: '<Types/>', method: 0 },
      { name: 'a/deflated.xml', data: 'hello '.repeat(100) },
      { name: 'b/descriptor.xml', data: 'with descriptor', descriptor: true },
      { name: 'b/nosig.xml', data: 'descriptor without signature', descriptor: true, descriptorSig: false },
      { name: 'ü/Jürgen.xml', data: 'Müller' },
      { name: 'empty.bin', data: '', method: 0 },
    ]);
    const { entries } = readZip(zip);
    assert.deepEqual(entries.map((e) => e.name), ['[Content_Types].xml', 'a/deflated.xml', 'b/descriptor.xml', 'b/nosig.xml', 'ü/Jürgen.xml', 'empty.bin']);
    assert.equal(dec.decode(entries[1].read()), 'hello '.repeat(100));
    assert.equal(dec.decode(entries[2].read()), 'with descriptor');
    assert.equal(dec.decode(entries[3].read()), 'descriptor without signature');
    assert.equal(dec.decode(entries[4].read()), 'Müller');
    assert.equal(entries[5].read().length, 0);
    // raw records tile the archive up to the central directory
    for (let i = 1; i < entries.length; i++) assert.equal(entries[i - 1].rawEnd, entries[i].localOffset);
  });

  test('bytes before the archive', () => {
    const zip = buildZip([{ name: 'x.txt', data: 'payload' }], { prefix: enc.encode('#!/bin/sh\nexit 0\n') });
    assert.equal(dec.decode(readZip(zip).entries[0].read()), 'payload');
  });

  test('a corrupted entry fails its CRC check', () => {
    const zip = buildZip([{ name: 'x.txt', data: 'payload', method: 0 }]);
    const e = readZip(zip).entries[0];
    zip[e.dataOffset] ^= 1;
    assert.throws(() => readZip(zip).entries[0].read(), /CRC-32/);
  });

  test('the end record is found behind the longest comment, and with a comment length past the end', () => {
    const long = buildZip([{ name: 'x.txt', data: 'payload' }], { comment: 'c'.repeat(0xffff) });
    assert.equal(dec.decode(readZip(long).entries[0].read()), 'payload');
    const cut = buildZip([{ name: 'x.txt', data: 'payload' }]);
    cut[cut.length - 2] = 10; // claims a 10-byte comment the file does not have
    assert.equal(dec.decode(readZip(cut).entries[0].read()), 'payload');
  });

  test('not a zip', () => {
    assert.throws(() => readZip(enc.encode('%PDF-1.7 hello')), /not a ZIP/);
  });

  test('ZIP64 archive written by Python', { skip: !HAVE_PYTHON && 'python3 missing' }, () => {
    const dir = mkdtempSync(join(tmpdir(), 'metaset-zip64-'));
    try {
      const file = join(dir, 'z64.zip');
      execFileSync('python3', ['-I', '-c', [
        'import sys, zipfile',
        'with zipfile.ZipFile(sys.argv[1], "w", zipfile.ZIP_DEFLATED) as z:',
        '    with z.open("big/one.xml", "w", force_zip64=True) as f: f.write(b"<a>" + b"x" * 5000 + b"</a>")',
        '    with z.open("two.txt", "w", force_zip64=True) as f: f.write("Jürgen".encode())',
      ].join('\n'), file]);
      const bytes = new Uint8Array(readFileSync(file));
      const { entries } = readZip(bytes);
      assert.equal(entries.length, 2);
      assert.equal(dec.decode(entries[0].read()).length, 5007);
      assert.equal(dec.decode(entries[1].read()), 'Jürgen');
      // copy one entry through, replace the other
      const out = writeZip([{ entry: entries[0] }, { name: 'two.txt', data: enc.encode('new') }], bytes);
      const again = readZip(out).entries;
      assert.deepEqual(rawRecord(out, again[0]), rawRecord(bytes, entries[0]));
      assert.equal(dec.decode(again[1].read()), 'new');
      assertValidZip(out);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('writeZip', () => {
  const source = buildZip(
    [
      { name: '[Content_Types].xml', data: '<Types/>', method: 0 },
      { name: 'word/document.xml', data: '<w:document>text</w:document>'.repeat(20) },
      { name: 'docProps/core.xml', data: '<dc:creator>Old Author</dc:creator>', descriptor: true },
      { name: 'ü.txt', data: 'non-ascii name', descriptor: true, descriptorSig: false },
    ],
    { comment: 'archive comment by Old Author' },
  );

  test('copies untouched entries byte for byte and replaces others', (t) => {
    const { entries } = readZip(source);
    const out = writeZip(
      [{ entry: entries[0] }, { entry: entries[1] }, { name: 'docProps/core.xml', data: enc.encode('<dc:creator>New</dc:creator>') }, { entry: entries[3] }],
      source,
    );
    const back = readZip(out).entries;
    assert.deepEqual(back.map((e) => e.name), ['[Content_Types].xml', 'word/document.xml', 'docProps/core.xml', 'ü.txt']);
    for (const i of [0, 1, 3]) assert.deepEqual(rawRecord(out, back[i]), rawRecord(source, entries[i]), back[i].name);
    assert.equal(dec.decode(back[2].read()), '<dc:creator>New</dc:creator>');
    assert.ok(!Buffer.from(out).includes('Old Author'), 'old value and archive comment are gone');
    assertValidZip(out, t);
  });

  test('new entries: stored when deflate does not help, UTF-8 flag for non-ASCII names', (t) => {
    const out = writeZip([
      { name: 'tiny', data: enc.encode('a') },
      { name: 'big.xml', data: enc.encode('<x/>'.repeat(1000)) },
      { name: 'Müller.xml', data: enc.encode('m') },
      { name: 'forced-stored', data: enc.encode('<x/>'.repeat(10)), method: 0 },
    ]);
    const e = readZip(out).entries;
    assert.equal(e[0].method, 0);
    assert.equal(e[1].method, 8);
    assert.equal(e[2].name, 'Müller.xml');
    assert.equal(e[2].flags & 0x800, 0x800);
    assert.equal(e[3].method, 0);
    assert.equal(dec.decode(e[1].read()), '<x/>'.repeat(1000));
    assertValidZip(out, t);
  });

  test('empty archive', (t) => {
    const out = writeZip([]);
    assert.equal(out.length, 22);
    assert.equal(readZip(out).entries.length, 0);
    assertValidZip(out, t, { unzip: false }); // unzip only warns "zipfile is empty"
  });

  test('copying from a source that `zip` itself wrote', { skip: !existsSync('/usr/bin/zip') && 'zip missing' }, (t) => {
    const dir = mkdtempSync(join(tmpdir(), 'metaset-zipcli-'));
    try {
      writeFileSync(join(dir, 'a.xml'), '<a>' + 'Jürgen '.repeat(300) + '</a>');
      writeFileSync(join(dir, 'b.txt'), 'b');
      execFileSync('/usr/bin/zip', ['-q', '-X', join(dir, 'z.zip'), 'a.xml', 'b.txt'], { cwd: dir });
      const bytes = new Uint8Array(readFileSync(join(dir, 'z.zip')));
      const { entries } = readZip(bytes);
      const out = writeZip([{ entry: entries[1] }, { entry: entries[0] }], bytes);
      const back = readZip(out).entries;
      assert.deepEqual(rawRecord(out, back[1]), rawRecord(bytes, entries[0]));
      assert.ok(dec.decode(back[1].read()).startsWith('<a>Jürgen'));
      assertValidZip(out, t);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
