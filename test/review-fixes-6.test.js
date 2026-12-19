// Fixes from a fifth review: allowances when reading earlier PDF revisions.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

const MiB = 1024 * 1024;
const older = (m) => m.older.map((o) => [o.key, o.raw, o.revision]);

const xmp = (creator, pad = 0) => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>${creator}</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta>${' '.repeat(pad)}<?xpacket end="w"?>`;
const packet = (creator, { pad = 0, filter = null, flate = false } = {}) => {
  let data = Buffer.from(xmp(creator, pad), 'utf8');
  let dict = '/Type /Metadata /Subtype /XML';
  if (flate) {
    data = deflateSync(data);
    dict += ' /Filter /FlateDecode';
  } else if (filter) dict += ` /Filter ${filter}`;
  return Buffer.concat([Buffer.from(`<< ${dict} /Length ${data.length} >>\nstream\n`, 'latin1'), data, Buffer.from('\nendstream', 'latin1')]);
};
const CAT = '<< /Type /Catalog /Pages 2 0 R /Metadata 12 0 R >>';

describe('earlier PDF revisions, fifth review', () => {
  const stored = (filter) => readMetadata(makePdf([
    { objects: [[1, CAT], ...pages(['a']), [12, packet('Oldest Name', { pad: 20 * MiB, flate: true })]], trailer: '/Root 1 0 R' },
    { objects: [[12, packet('Middle Name', { pad: 20 * MiB, filter })]], trailer: '/Root 1 0 R' },
    { objects: [[12, packet('New Name')]], trailer: '/Root 1 0 R' },
  ], { version: '2.0' }));

  test('an earlier packet with an empty filter list counts its bytes against the allowance', () => {
    // /Filter [] is the bytes as stored, as no filter is: 20 MiB of the
    // allowance, so the oldest 20 MiB packet is past it. It was counted as 1.
    const m = stored('[]');
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Middle Name', 1]]);
  });

  test('guard: an earlier packet with no filter counts its bytes', () => {
    assert.deepEqual(older(stored(null)), [['Author', 'Middle Name', 1]]);
  });

  test('the current object stream, listed again at the same offset by a later update, is not read again as an older one', () => {
    // Revision 2 packs Info into object stream 20 (20 MiB), revision 1 into
    // 21 (20 MiB). The newest update lists 21 and Info again where revision 1
    // wrote them. Reading 21 again as an older stream used 20 MiB of the
    // allowance, so the oldest stream was skipped and its Author hidden.
    const pad = (num) => [num, `(${' '.repeat(20 * MiB)})`];
    const base = Buffer.from(makePdf([
      { objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['a'])], objStm: { num: 20, objects: [[10, '<< /Author (Oldest Name) >>'], pad(98)] }, xrefStream: 30, trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [], objStm: { num: 21, objects: [[10, '<< /Author (New Name) >>'], pad(97)] }, xrefStream: 31, trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' }));
    const s = base.toString('latin1');
    const stm21 = s.lastIndexOf('\n21 0 obj') + 1;
    const prev = +/startxref\n(\d+)\n%%EOF\n$/.exec(s)[1];
    // Newest update: object 40, then an xref stream (41) listing 10 (in 21),
    // 21 (at its old offset), 40 and 41.
    const obj40 = base.length;
    const body40 = '40 0 obj\n<< >>\nendobj\n';
    const xrefAt = obj40 + body40.length;
    const row = (type, a, b) => {
      const r = Buffer.alloc(7);
      r.writeUInt8(type, 0);
      r.writeUInt32BE(a, 1);
      r.writeUInt16BE(b, 5);
      return r;
    };
    const z = deflateSync(Buffer.concat([row(2, 21, 0), row(1, stm21, 0), row(1, obj40, 0), row(1, xrefAt, 0)]));
    const tail = Buffer.concat([
      Buffer.from(`${body40}41 0 obj\n<< /Type /XRef /W [1 4 2] /Index [10 1 21 1 40 2] /Size 99 /Root 1 0 R /Info 10 0 R /Prev ${prev} /Filter /FlateDecode /Length ${z.length} >>\nstream\n`, 'latin1'),
      z,
      Buffer.from(`\nendstream\nendobj\nstartxref\n${xrefAt}\n%%EOF\n`, 'latin1'),
    ]);
    const m = readMetadata(new Uint8Array(Buffer.concat([base, tail])));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(older(m), [['Author', 'Oldest Name', 2]]);
  });
});
