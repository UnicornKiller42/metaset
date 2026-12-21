// Strings, dates, XMP and inflate, one piece at a time.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateSync, deflateRawSync } from 'node:zlib';
import { decodeText, encodeText, parseIsoDate, parsePdfDate, pdfDateToIso, partsToPdf, toDateParts } from '../src/text.js';
import { parseXmp, buildXmp } from '../src/xmp.js';
import { inflate } from '../src/inflate.js';
import { Lexer, parseValue, serialize, PDFDict, PDFString, PDFName, PDFRef } from '../src/objects.js';

const bytes = (...a) => Uint8Array.from(a);
const parse = (s) => parseValue(new Lexer(new Uint8Array(Buffer.from(s, 'latin1'))));

describe('text strings', () => {
  test('PDFDocEncoding, including the characters that differ from Latin-1', () => {
    assert.equal(decodeText(bytes(0x43, 0x61, 0x66, 0xe9)), 'Café');
    assert.equal(decodeText(bytes(0x84, 0x85, 0x80, 0xa0, 0x92, 0x93)), '—–•€™ﬁ');
    assert.equal(decodeText(bytes(0x18, 0x1f)), '˘˜');
  });

  test('UTF-16BE with BOM, language escapes dropped; UTF-16LE; UTF-8 with BOM', () => {
    assert.equal(decodeText(bytes(0xfe, 0xff, 0x00, 0x4a, 0x00, 0xfc)), 'Jü');
    assert.equal(decodeText(bytes(0xfe, 0xff, 0x00, 0x1b, 0x00, 0x64, 0x00, 0x65, 0x00, 0x1b, 0x00, 0x41)), 'A');
    assert.equal(decodeText(bytes(0xff, 0xfe, 0x4a, 0x00, 0xfc, 0x00)), 'Jü');
    assert.equal(decodeText(bytes(0xef, 0xbb, 0xbf, 0x4a, 0xc3, 0xbc)), 'Jü');
  });

  test('literal string escapes and hex strings', () => {
    assert.equal(decodeText(parse('(a\\(b\\)\\\\c\\n\\101\\7)').bytes), 'a(b)\\c\nA\x07');
    assert.equal(decodeText(parse('(split \\\nline)').bytes), 'split line');
    assert.equal(decodeText(parse('(nested (parens) ok)').bytes), 'nested (parens) ok');
    assert.equal(decodeText(parse('<48 65 6C6C 6F>').bytes), 'Hello');
    assert.equal(decodeText(parse('<4142 4>').bytes), 'AB@'); // odd digit count: last is padded with 0
    assert.equal(decodeText(parse('<FEFF00 4A00FC>').bytes), 'Jü');
  });

  test('encoding: ASCII as a literal, anything else as UTF-16BE hex', () => {
    const a = encodeText('Plain (text)');
    assert.equal(a.hex, false);
    assert.equal(serialize(a), '(Plain \\(text\\))');
    const u = encodeText('Jürgen');
    assert.equal(u.hex, true);
    assert.equal(serialize(u), '<FEFF004A00FC007200670065006E>');
    for (const s of ['Jürgen Müller', 'Ζωή', '日本語', '🦄', 'a\\b(c', '']) assert.equal(decodeText(encodeText(s).bytes), s);
  });
});

describe('dates', () => {
  test('full dates with offsets become ISO with offset', () => {
    assert.equal(pdfDateToIso("D:20240102030405+01'00'"), '2024-01-02T03:04:05+01:00');
    assert.equal(pdfDateToIso("D:20240102030405-05'30'"), '2024-01-02T03:04:05-05:30');
    assert.equal(pdfDateToIso('D:20240102030405Z'), '2024-01-02T03:04:05Z');
    assert.equal(pdfDateToIso("D:20240102030405Z00'00'"), '2024-01-02T03:04:05Z');
  });

  test('lenient forms: no apostrophes, trailing apostrophe missing, no D:, partial dates', () => {
    assert.equal(pdfDateToIso('D:20240102030405+0100'), '2024-01-02T03:04:05+01:00');
    assert.equal(pdfDateToIso("D:20240102030405+01'00"), '2024-01-02T03:04:05+01:00');
    assert.equal(pdfDateToIso("D:20240102030405+01'"), '2024-01-02T03:04:05+01:00');
    assert.equal(pdfDateToIso('20240102030405'), '2024-01-02T03:04:05');
    assert.equal(pdfDateToIso('D:2024'), '2024-01-01T00:00:00');
    assert.equal(pdfDateToIso('D:202403'), '2024-03-01T00:00:00');
  });

  test('not dates', () => {
    for (const s of ['', 'yesterday', 'D:20241399000000', 'D:2024010203040']) assert.equal(pdfDateToIso(s), null, s);
  });

  test('a day the month does not have is not a date', () => {
    for (const s of ['D:20230229120000Z', "D:20240431101112+01'00'", 'D:20240631', 'D:19000229', '20230230']) assert.equal(parsePdfDate(s), null, s);
    for (const s of ['2023-02-29T12:00:00Z', '2024-04-31', '2024-06-31T10:00:00+02:00', '1900-02-29']) assert.equal(parseIsoDate(s), null, s);
    assert.equal(pdfDateToIso('D:20240229120000Z'), '2024-02-29T12:00:00Z');
    assert.equal(pdfDateToIso('D:20000229'), '2000-02-29T00:00:00');
    assert.equal(pdfDateToIso('D:00000229'), '0000-02-29T00:00:00');
    assert.equal(parseIsoDate('2024-02-29T10:00:00Z').d, 29);
    assert.equal(parseIsoDate('2024-12-31').d, 31);
  });

  test('an ISO zone past 23 hours or 59 minutes is not a date, as in a PDF date', () => {
    for (const s of ['2024-01-02T03:04:05+24:00', '2024-01-02T03:04:05-25', '2024-01-02T03:04:05+05:60', '2024-01-02T03:04:05+9999']) assert.equal(parseIsoDate(s), null, s);
    assert.equal(parseIsoDate('2024-01-02T03:04:05+14:00').tz, '+14:00');
    assert.equal(parseIsoDate('2024-01-02T03:04:05-1230').tz, '-12:30');
    assert.equal(toDateParts('2024-01-02T03:04:05+25:00'), null);
  });

  test('encoding keeps the offset the caller gave', () => {
    assert.equal(partsToPdf(toDateParts('2024-02-03T10:11:12+01:00')), "D:20240203101112+01'00'");
    assert.equal(partsToPdf(toDateParts('2024-02-03T10:11:12-07:30')), "D:20240203101112-07'30'");
    assert.equal(partsToPdf(toDateParts('2024-02-03T10:11:12Z')), 'D:20240203101112Z');
    assert.equal(partsToPdf(toDateParts('2024-02-03T10:11:12.345+0200')), "D:20240203101112+02'00'");
    assert.equal(partsToPdf(toDateParts('2024-02-03')), 'D:20240203000000');
    assert.equal(partsToPdf(toDateParts("D:20240203101112+01'00'")), "D:20240203101112+01'00'");
    const d = new Date(2024, 1, 3, 10, 11, 12);
    assert.match(partsToPdf(toDateParts(d)), /^D:20240203101112[+-]\d\d'\d\d'$/);
    assert.equal(toDateParts('not a date'), null);
  });

  test('round trip PDF -> parts -> PDF', () => {
    for (const s of ["D:19991231235959+14'00'", "D:20000101000000-12'00'", 'D:20200229120000Z']) assert.equal(partsToPdf(parsePdfDate(s)), s);
  });
});

describe('XMP', () => {
  test('a written packet parses back to the same fields', () => {
    const x = buildXmp({
      title: 'T <&> "q"', author: 'Jürgen Müller', subject: 'S', keywords: 'k1, k2', producer: 'P', creatorTool: 'C',
      createDate: '2024-01-02T03:04:05+01:00', modifyDate: '2024-01-03T03:04:05+01:00', metadataDate: '2024-01-03T03:04:05+01:00',
      documentId: 'uuid:a', instanceId: 'uuid:b', custom: { Company: 'X & Y', 'bad key': 'skipped' }, trapped: 'False',
    });
    const f = parseXmp(x);
    assert.equal(f['dc:title'], 'T <&> "q"');
    assert.deepEqual(f['dc:creator'], ['Jürgen Müller']);
    assert.equal(f['dc:description'], 'S');
    assert.equal(f['pdf:Keywords'], 'k1, k2');
    assert.equal(f['pdf:Producer'], 'P');
    assert.equal(f['pdf:Trapped'], 'False');
    assert.equal(f['xmp:CreatorTool'], 'C');
    assert.equal(f['xmp:CreateDate'], '2024-01-02T03:04:05+01:00');
    assert.equal(f['xmp:ModifyDate'], '2024-01-03T03:04:05+01:00');
    assert.equal(f['xmp:MetadataDate'], '2024-01-03T03:04:05+01:00');
    assert.equal(f['xmpMM:DocumentID'], 'uuid:a');
    assert.equal(f['xmpMM:InstanceID'], 'uuid:b');
    assert.equal(f['pdfx:Company'], 'X & Y');
    assert.ok(!Object.keys(f).some((k) => k.includes('bad')));
    assert.match(x, /^<\?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"\?>/);
    assert.match(x, /<\?xpacket end="w"\?>$/);
  });

  test('attribute form, other prefixes for known namespaces, entities', () => {
    const x = `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
      <rdf:Description rdf:about="" xmlns:xap="http://ns.adobe.com/xap/1.0/" xmlns:p="http://ns.adobe.com/pdf/1.3/"
        xap:CreatorTool="Tool &amp; Co" p:Producer='Prod &#x263A;'/>
      <rdf:Description rdf:about="" xmlns:d="http://purl.org/dc/elements/1.1/">
        <d:title><rdf:Alt><rdf:li xml:lang="de">Titel</rdf:li><rdf:li xml:lang="x-default">Title</rdf:li></rdf:Alt></d:title>
        <d:creator><rdf:Seq><rdf:li>A</rdf:li><rdf:li>B</rdf:li></rdf:Seq></d:creator>
      </rdf:Description></rdf:RDF></x:xmpmeta>`;
    const f = parseXmp(x);
    assert.equal(f['xmp:CreatorTool'], 'Tool & Co');
    assert.equal(f['pdf:Producer'], 'Prod ☺');
    assert.equal(f['dc:title'], 'Title');
    assert.deepEqual(f['dc:creator'], ['A', 'B']);
  });

  test('empty or missing packet', () => {
    assert.deepEqual(parseXmp(null), {});
    assert.deepEqual(parseXmp(''), {});
  });
});

describe('inflate', () => {
  test('matches zlib on text, binary and empty data', () => {
    const samples = [
      Buffer.from('BT /F1 12 Tf (Hello) Tj ET '.repeat(500)),
      Buffer.from(Array.from({ length: 70000 }, (_, i) => (i * 7919 + (i >> 3)) & 0xff)),
      Buffer.alloc(0),
      Buffer.from('a'),
    ];
    for (const s of samples) {
      for (const level of [0, 1, 9]) assert.deepEqual(Buffer.from(inflate(deflateSync(s, { level }))), s);
      assert.deepEqual(Buffer.from(inflate(deflateRawSync(s))), s);
    }
  });

  test('truncated data gives what was decoded so far', () => {
    const s = Buffer.from('0123456789'.repeat(1000));
    const z = deflateSync(s, { level: 0 }); // stored blocks: truncation keeps a clean prefix
    const out = inflate(z.subarray(0, z.length - 500));
    assert.ok(out.length > 0 && out.length < s.length);
    assert.deepEqual(Buffer.from(out), s.subarray(0, out.length));
  });
});

describe('objects', () => {
  test('parse and serialize round trip', () => {
    const v = parse('<< /Type /Page /A [1 -2.5 .5 3 0 R (x\\)y) <00FF> true null /N#20ame] /D << /E false >> >>');
    assert.ok(v instanceof PDFDict);
    assert.equal(v.get('Type').name, 'Page');
    const a = v.get('A');
    assert.equal(a[1], -2.5);
    assert.equal(a[2], 0.5);
    assert.ok(a[3] instanceof PDFRef && a[3].num === 3);
    assert.ok(a[4] instanceof PDFString);
    assert.equal(a[8].name, 'N ame');
    assert.equal(serialize(v), '<</Type /Page /A [1 -2.5 .5 3 0 R (x\\)y) <00FF> true null /N#20ame] /D <</E false>>>>');
    assert.equal(serialize(new PDFName('a/b#c')), '/a#2Fb#23c');
  });

  test('comments are skipped, numbers are read leniently', () => {
    const v = parse('[1 % a comment\n 2 --3 4.5.6]');
    assert.deepEqual(v, [1, 2, -3, 4.5]);
  });
});
