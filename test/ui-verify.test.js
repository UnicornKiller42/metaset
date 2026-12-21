// src/verify.js: the read-back check that old values are gone from the
// saved file, in plain bytes, compressed PDF streams and zip entries.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import { textForms, findValue, checkGone, haystacks, zipEntries, binary } from '../src/verify.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import * as m from '../src/ui-model.js';
import { FIXTURES } from './fixtures.js';
import { makePdf, pages, stream, findValue as helperFind } from './helpers.js';

const u8 = (s) => new Uint8Array(Buffer.from(s, 'latin1'));

// A minimal zip: [name, text, deflate?] entries.
function makeZip(entries) {
  const locals = [];
  const centrals = [];
  let off = 0;
  for (const [name, text, deflate] of entries) {
    const raw = Buffer.from(text, 'utf8');
    const data = deflate ? deflateRawSync(raw) : raw;
    const n = Buffer.from(name);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(deflate ? 8 : 0, 8);
    lh.writeUInt32LE(data.length, 18); lh.writeUInt32LE(raw.length, 22); lh.writeUInt16LE(n.length, 26);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 6); ch.writeUInt16LE(deflate ? 8 : 0, 10);
    ch.writeUInt32LE(data.length, 20); ch.writeUInt32LE(raw.length, 24); ch.writeUInt16LE(n.length, 28); ch.writeUInt32LE(off, 42);
    locals.push(lh, n, data);
    centrals.push(ch, n);
    off += 30 + n.length + data.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(entries.length, 8); eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12); eocd.writeUInt32LE(off, 16);
  return new Uint8Array(Buffer.concat([...locals, cd, eocd]));
}

describe('verify', () => {
  test('text forms: Latin-1, UTF-8, UTF-16BE, hex in both cases, XML escapes', () => {
    const f = textForms('Jü&');
    assert.ok(f.includes('J\xfc&'));
    assert.ok(f.includes('J\xc3\xbc&'));
    assert.ok(f.includes('\x00J\x00\xfc\x00&'));
    assert.ok(f.includes('004a00fc0026'));
    assert.ok(f.includes('004A00FC0026'));
    assert.ok(f.includes('J\xc3\xbc&amp;'));
    assert.ok(textForms('日本').every((s) => s.length >= 3));
    assert.deepEqual(textForms('ab').filter((s) => s === 'ab'), []);
  });

  test('text forms: UTF-16LE, as Windows writes a non-Latin name', () => {
    const name = 'Ярослава Квітка';
    const le = Buffer.from(name, 'utf16le').toString('latin1');
    assert.ok(textForms(name).includes(le));
    assert.ok(textForms('Jü&').includes('J\x00\xfc\x00&\x00'));
    const bytes = new Uint8Array(Buffer.concat([Buffer.from('XPAuthor\0\0'), Buffer.from(`${name}\0`, 'utf16le'), Buffer.from([0, 0, 7])]));
    assert.deepEqual(findValue(bytes, name), [le]);
    assert.deepEqual(checkGone(bytes, [name]).map((x) => x.value), [name]);
    assert.deepEqual(findValue(new Uint8Array(Buffer.from(name, 'utf16le').subarray(0, 8)), name), []);
  });

  test('binary() handles more than one chunk', () => {
    const b = new Uint8Array(70000).map((_, i) => i & 0xff);
    const s = binary(b);
    assert.equal(s.length, 70000);
    assert.equal(s.charCodeAt(69999), 69999 & 0xff);
  });

  test('finds values in plain bytes, UTF-16 hex strings and compressed streams', () => {
    const pdf = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['x']), [9, stream('', 'hidden Zoë Secret here', { flate: true })], [10, '<< /Author <FEFF004A00FC0072006700650E> >>']],
      trailer: '/Root 1 0 R /Info 10 0 R',
    }]);
    assert.notDeepEqual(findValue(pdf, 'Zoë Secret'), []);
    assert.notDeepEqual(findValue(pdf, 'Jürg'), []);
    assert.deepEqual(findValue(pdf, 'Nobody Here'), []);
    // agrees with the test helper, which uses node:zlib
    for (const v of ['Zoë Secret', 'Jürg', 'Nobody Here']) assert.equal(findValue(pdf, v).length > 0, helperFind(pdf, v).length > 0, v);
  });

  test('finds values in UTF-16LE text, as Office parts may be written', () => {
    const part = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('<x Target="C:\\Users\\jane.doe\\a.docx"/>', 'utf16le')]);
    assert.notDeepEqual(findValue(part, 'jane.doe'), []);
  });

  test('zip entries, stored and deflated', () => {
    const zip = makeZip([['docProps/core.xml', '<dc:creator>Alice &amp; Bob</dc:creator>', true], ['a.txt', 'plain Stored Value', false]]);
    assert.equal(zipEntries(zip).length, 2);
    assert.equal(haystacks(zip).length, 3);
    assert.notDeepEqual(findValue(zip, 'Alice & Bob'), []);
    assert.notDeepEqual(findValue(zip, 'Stored Value'), []);
    assert.deepEqual(findValue(zip, 'Carol'), []);
    assert.deepEqual(zipEntries(u8('not a zip at all, just text that is long enough')), []);
  });

  test('after a rewrite the old values are gone, the new ones are there', () => {
    const bytes = FIXTURES.basic.pdf();
    const before = readMetadata(bytes);
    const fields = m.fieldList('pdf', before.info);
    const initial = m.formFromValues(fields, before.info);
    const form = structuredClone(initial);
    form.Author = 'Grace Newauthor';
    form.Producer = 'Skia/PDF m159';
    form.CreationDate = { local: '2024-02-03T10:11:12', offset: '+01:00' };
    const out = writeMetadata(bytes, m.buildChanges(fields, initial, form));
    const after = readMetadata(out);
    const items = m.oldValuesToCheck(fields, before.raw, after.info, Object.entries(before.xmpFields));
    const terms = items.flatMap((i) => i.terms);
    assert.ok(terms.includes('Alice Oldauthor'));
    assert.ok(terms.includes('20110203040506'));
    assert.ok(!terms.includes('Old Title Plain')); // kept, so not searched
    for (const r of checkGone(out, terms)) assert.deepEqual(r.found, [], r.value);
    assert.notDeepEqual(findValue(out, 'Grace Newauthor'), []);
  });

  test('old values written in the page text are reported as found', () => {
    const pdf = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['Alice Oldauthor'], { flate: true }), [10, '<< /Author (Alice Oldauthor) >>']],
      trailer: '/Root 1 0 R /Info 10 0 R',
    }]);
    const out = writeMetadata(pdf, { info: { Author: 'Someone Else' } });
    const [r] = checkGone(out, ['Alice Oldauthor']);
    assert.notDeepEqual(r.found, []);
  });
});
