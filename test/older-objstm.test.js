// An earlier revision's objects can sit in an object stream that a later
// revision replaced with a new one. The old stream is still in the file, so
// the Info dictionary or catalog it held is read as that revision saw it,
// and its values count as older values like any other.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';
import { makePdf, pages, stream } from './helpers.js';

const xmp = (creator) => `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>${creator}</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;
const meta = (creator) => stream('/Type /Metadata /Subtype /XML', xmp(creator));
const CAT = (m = 12) => `<< /Type /Catalog /Pages 2 0 R /Metadata ${m} 0 R >>`;
const older = (bytes) => readMetadata(bytes).older.map((o) => [o.key, o.raw, o.revision]);

// Two revisions with xref streams; each packs the catalog and the Info
// dictionary into its own object stream (20, then 21).
const twoStreams = (oldInfo, newInfo) => makePdf([
  { objects: [...pages(['a']), [12, meta('Old Name')]], objStm: { num: 20, objects: [[1, CAT()], [10, oldInfo]] }, xrefStream: 30, trailer: '/Root 1 0 R /Info 10 0 R' },
  { objects: [], objStm: { num: 21, objects: [[1, CAT()], [10, newInfo]] }, xrefStream: 31, trailer: '/Root 1 0 R /Info 10 0 R' },
], { version: '1.7' });

describe("an earlier revision's object stream", () => {
  test('an Info dictionary in a replaced object stream gives its old values', () => {
    const m = readMetadata(twoStreams('<< /Author (Old Name) >>', '<< /Author (New Name) >>'));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(m.older.map((o) => [o.key, o.raw, o.revision]), [['Author', 'Old Name', 1]]);
  });

  test('a value the current object stream still holds is not an older one', () => {
    assert.deepEqual(older(twoStreams('<< /Author (Same Name) /Title (T) >>', '<< /Author (Same Name) /Title (T) >>')), []);
  });

  test('a catalog in a replaced object stream leads to the old XMP packet', () => {
    const bytes = makePdf([
      { objects: [...pages(['a']), [12, meta('Petra Objstm')]], objStm: { num: 20, objects: [[1, CAT(12)]] }, xrefStream: 30, trailer: '/Root 1 0 R' },
      { objects: [[13, meta('New Name')]], objStm: { num: 21, objects: [[1, CAT(13)]] }, xrefStream: 31, trailer: '/Root 1 0 R' },
    ], { version: '2.0' });
    assert.deepEqual(older(bytes), [['Author', 'Petra Objstm', 1]]);
  });

  test('a revision that only adds an object shows the old values one revision further back', () => {
    // The newest revision only adds an object, so the old Info is two back.
    const bytes = makePdf([
      { objects: [...pages(['a']), [12, meta('X')]], objStm: { num: 20, objects: [[1, CAT()], [10, '<< /Author (Old Name) >>']] }, xrefStream: 30, trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [], objStm: { num: 21, objects: [[1, CAT()], [10, '<< /Author (New Name) >>']] }, xrefStream: 31, trailer: '/Root 1 0 R /Info 10 0 R' },
      { objects: [[40, '<< >>']], xrefStream: 32, trailer: '/Root 1 0 R /Info 10 0 R' },
    ], { version: '1.7' });
    assert.deepEqual(older(bytes), [['Author', 'Old Name', 2]]);
  });

  test('a broken earlier object stream is skipped, not a failure', () => {
    const good = twoStreams('<< /Author (Old Name) >>', '<< /Author (New Name) >>');
    const s = Buffer.from(good).toString('latin1');
    // Corrupt the compressed data of object stream 20 (the earlier one),
    // keeping the file's length so every offset stays right.
    const head = s.indexOf('20 0 obj');
    const at = s.indexOf('stream\n', head) + 'stream\n'.length;
    const bad = Buffer.from(s, 'latin1');
    bad.fill(0x41, at, at + 8);
    const m = readMetadata(new Uint8Array(bad));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(m.older, []);
  });

  test('an earlier object stream with a bad /Type or /First is skipped', () => {
    const good = twoStreams('<< /Author (Old Name) >>', '<< /Author (New Name) >>');
    const s = Buffer.from(good).toString('latin1');
    // Object 20 claims to be no object stream; its /First is past its data.
    const bad = Buffer.from(s.replace(/(20 0 obj\n<< \/Type \/ObjStm \/N \d+ \/First )(\d+)/, (all, pre, first) => pre + '9'.repeat(first.length)), 'latin1');
    const notStm = Buffer.from(s.replace('20 0 obj\n<< /Type /ObjStm', '20 0 obj\n<< /Type /ObjStX'), 'latin1');
    assert.equal(notStm.length, good.length);
    assert.deepEqual(older(new Uint8Array(notStm)), []);
    assert.equal(bad.length, good.length);
    const m = readMetadata(new Uint8Array(bad));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(m.older, []);
  });

  test('an earlier object stream that unpacks to too much is skipped', () => {
    // Revision 1's Info dictionary sits behind padding in its object stream:
    // 1 MiB is read, 40 MiB is more than metaset unpacks from earlier
    // object streams, so that one is left unread.
    const padded = (mib) => twoStreams(' '.repeat(mib * 1024 * 1024) + '<< /Author (Hidden Name) >>', '<< /Author (New Name) >>');
    assert.deepEqual(older(padded(1)), [['Author', 'Hidden Name', 1]]);
    const m = readMetadata(padded(40));
    assert.equal(m.info.Author, 'New Name');
    assert.deepEqual(m.older, []);
  });

  test('at most 32 earlier object streams are read', () => {
    // 41 revisions, each with its own object stream holding the catalog and
    // an Info dictionary with another author.
    const revs = Array.from({ length: 41 }, (_, k) => ({
      objects: k === 0 ? [...pages(['a']), [12, meta('X')]] : [],
      objStm: { num: 100 + k, objects: [[1, CAT()], [10, `<< /Author (Name ${k}) >>`]] },
      xrefStream: 200 + k,
      trailer: '/Root 1 0 R /Info 10 0 R',
    }));
    const list = older(makePdf(revs, { version: '1.7' }));
    assert.equal(list.length, 32);
    assert.deepEqual(list[0], ['Author', 'Name 39', 1]);
    assert.deepEqual(list[31], ['Author', 'Name 8', 32]);
  });
});
