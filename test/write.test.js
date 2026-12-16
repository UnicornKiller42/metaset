// The guarantees that matter most: after writeMetadata the old values are
// gone from every byte (compressed streams included), Info and XMP agree,
// pdf.js still reads the same pages and text, and "remove everything"
// leaves nothing behind.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata, EncryptedPDFError } from '../src/pdf.js';
import { FIXTURES, encryptedPdf, signedPdf } from './fixtures.js';
import { assertAbsent, findValue, pdfjsRead } from './helpers.js';

const latin1 = (b) => Buffer.from(b).toString('latin1');

const NEW = {
  Title: 'Bewerbung Projektleitung',
  Author: 'Grace Newauthor',
  Subject: 'Application documents',
  Keywords: 'alpha, beta',
  Creator: 'Microsoft® Word für Microsoft 365',
  Producer: 'Microsoft® Word für Microsoft 365',
  CreationDate: '2024-02-03T10:11:12+01:00',
  ModDate: '2024-02-04T09:08:07+01:00',
};

const changesFor = (name) => {
  if (name === 'custom') return { ...NEW, Company: 'Newco GmbH', Department: null, SourceModified: null };
  if (name === 'unicode') return { ...NEW, Author: 'Zoë Ångström' };
  return NEW;
};

// Info and XMP say the same thing, key by key.
function assertAgree(meta) {
  const { info, xmpFields: x } = meta;
  const pairs = [
    ['Title', x['dc:title']],
    ['Author', x['dc:creator']?.join('; ')],
    ['Subject', x['dc:description']],
    ['Keywords', x['pdf:Keywords']],
    ['Producer', x['pdf:Producer']],
    ['Creator', x['xmp:CreatorTool']],
    ['CreationDate', x['xmp:CreateDate']],
    ['ModDate', x['xmp:ModifyDate']],
  ];
  for (const [key, xv] of pairs) assert.equal(xv, info[key], `Info ${key} and XMP disagree`);
  assert.equal(x['xmp:MetadataDate'], info.ModDate);
  for (const key of Object.keys(info)) {
    if (!['Title', 'Author', 'Subject', 'Keywords', 'Producer', 'Creator', 'CreationDate', 'ModDate', 'Trapped'].includes(key)) {
      assert.equal(x[`pdfx:${key}`], info[key], `custom key ${key} missing from XMP`);
    }
  }
  assert.match(x['xmpMM:DocumentID'], /^uuid:[0-9a-f-]{36}$/);
  assert.match(x['xmpMM:InstanceID'], /^uuid:[0-9a-f-]{36}$/);
  assert.notEqual(x['xmpMM:DocumentID'], x['xmpMM:InstanceID']);
}

// One body, one xref table, no incremental-update traces.
function assertSingleRevision(out) {
  const s = latin1(out);
  assert.equal(s.match(/%%EOF/g).length, 1);
  assert.equal(s.match(/\bxref\b/g).length, 1);
  assert.equal(s.match(/\btrailer\b/g).length, 1);
  assert.doesNotMatch(s, /\/Prev\b/);
  assert.doesNotMatch(s, /\/ObjStm\b/);
  assert.doesNotMatch(s, /\/Type\s*\/XRef\b/);
  assert.doesNotMatch(s, /\/XRefStm\b/);
  assert.equal(readMetadata(out).revisions, 1);
  assert.equal(readMetadata(out).repaired, false, 'output xref must be valid as written');
}

for (const [name, fx] of Object.entries(FIXTURES)) {
  describe(`fixture: ${name}`, () => {
    test('the fixture itself carries the old values (sanity)', () => {
      const input = fx.pdf();
      const hits = fx.old.filter((v) => findValue(input, v).length);
      assert.deepEqual(hits, fx.old, 'every "old" value must be findable in the input, or the absence check proves nothing');
    });

    test('set new values: old values are gone from all bytes, also inflated', () => {
      const out = writeMetadata(fx.pdf(), { info: changesFor(name) });
      assertAbsent(out, [...fx.old, ...(fx.derived ?? [])]);
      assertSingleRevision(out);
    });

    test('Info and XMP agree in the output', () => {
      const out = writeMetadata(fx.pdf(), { info: changesFor(name) });
      const m = readMetadata(out);
      const expected = Object.fromEntries(Object.entries(changesFor(name)).filter(([, v]) => v != null));
      assert.deepEqual(m.info, expected);
      assertAgree(m);
    });

    test('pdf.js opens the output: same pages and text, new metadata', async () => {
      const input = fx.pdf();
      const before = await pdfjsRead(input);
      assert.deepEqual(before.text, fx.text);
      const want = changesFor(name);
      const after = await pdfjsRead(writeMetadata(input, { info: want }));
      assert.equal(after.pages, before.pages);
      assert.deepEqual(after.text, before.text);
      assert.equal(after.info.Title, want.Title);
      assert.equal(after.info.Author, want.Author);
      assert.equal(after.info.Producer, want.Producer);
      assert.equal(after.info.Creator, want.Creator);
      assert.equal(after.info.CreationDate, "D:20240203101112+01'00'");
      assert.ok(after.metadata, 'pdf.js finds the XMP packet');
      assert.equal(after.metadata.get('dc:title'), want.Title);
      assert.deepEqual(after.metadata.get('dc:creator'), [want.Author]);
      if (name === 'custom') {
        assert.equal(after.info.Custom?.get('Company'), 'Newco GmbH');
        assert.equal(after.info.Custom?.get('Department'), undefined);
      }
    });

    test('remove everything: no Info values, no XMP, nothing old left', async () => {
      const input = fx.pdf();
      const out = writeMetadata(input, { removeAll: true });
      const m = readMetadata(out);
      assert.deepEqual(m.info, {});
      assert.equal(m.xmp, null);
      assert.doesNotMatch(latin1(out), /\/Info\b|\/Metadata\b/);
      assertAbsent(out, [...fx.old, ...(fx.derived ?? [])]);
      assertSingleRevision(out);
      const before = await pdfjsRead(input);
      const after = await pdfjsRead(out);
      assert.equal(after.pages, before.pages);
      assert.deepEqual(after.text, before.text);
      assert.equal(after.metadata, null);
      for (const k of ['Title', 'Author', 'Subject', 'Keywords', 'Creator', 'Producer', 'CreationDate', 'ModDate', 'Custom']) {
        assert.equal(after.info[k], undefined, `pdf.js still sees ${k}`);
      }
    });

    test('the output can be rewritten again', () => {
      const once = writeMetadata(fx.pdf(), { info: changesFor(name) });
      const twice = writeMetadata(once, { info: { Title: 'Second pass' } });
      const m = readMetadata(twice);
      assert.equal(m.info.Title, 'Second pass');
      assert.equal(m.info.Author, changesFor(name).Author);
      assertAgree(m);
      assertAbsent(twice, ['Bewerbung Projektleitung']);
    });
  });
}

describe('reading the fixtures', () => {
  test('incremental update: the newest Info wins', () => {
    const m = readMetadata(FIXTURES.incremental.pdf());
    assert.equal(m.info.Author, 'Carol Secondrevision');
    assert.equal(m.info.ModDate, '2010-06-07T08:09:10-05:00');
    assert.equal(m.revisions, 2);
    assert.equal(m.pageCount, 2);
  });

  test('object streams and xref streams', () => {
    const m = readMetadata(FIXTURES.objstm.pdf());
    assert.equal(m.info.Author, 'Erin Laterauthor');
    assert.equal(m.pdfVersion, '1.5');
    assert.equal(m.pageCount, 1);
    assert.equal(m.repaired, false);
  });

  test('XMP: the packet and its fields', () => {
    const m = readMetadata(FIXTURES.xmp.pdf());
    assert.match(m.xmp, /Xmp Only Person/);
    assert.deepEqual(m.xmpFields['dc:creator'], ['Xmp Only Person']);
    assert.equal(m.xmpFields['xmp:CreatorTool'], 'Xmp Writer Suite 7.1');
    assert.equal(m.xmpFields['pdf:Producer'], 'Xmp Producer Engine 3.3');
    assert.equal(m.xmpFields['xmp:CreateDate'], '2012-03-04T05:06:07+01:00');
  });

  test('non-ASCII strings: UTF-16BE, PDFDocEncoding, escapes', () => {
    const m = readMetadata(FIXTURES.unicode.pdf());
    assert.equal(m.info.Author, 'Jürgen Müller');
    assert.equal(m.info.Title, 'Café — Menü');
    assert.equal(m.info.Producer, 'Old Production');
    assert.equal(m.info.CreationDate, '2015-06-07T08:09:10+02:00');
    assert.equal(m.raw.CreationDate, "D:20150607080910+02'00'");
  });

  test('custom keys', () => {
    const m = readMetadata(FIXTURES.custom.pdf());
    assert.equal(m.info.Company, 'Oldco Holdings');
    assert.equal(m.info.Department, 'Secret Dept Nine');
  });
});

describe('options and edge cases', () => {
  test('keys not mentioned are kept; the old XMP is regenerated anyway', () => {
    const out = writeMetadata(FIXTURES.xmp.pdf(), { info: { Author: 'Only Author Changed' } });
    const m = readMetadata(out);
    assert.equal(m.info.Title, 'Quarterly Draft');
    assert.equal(m.info.Author, 'Only Author Changed');
    assertAgree(m);
    assertAbsent(out, ['Xmp Only Person', 'Page Level Person', 'Hidden History Editor', '11111111-2222-3333-4444-555555555555']);
  });

  test('null and empty string remove a key', () => {
    const m = readMetadata(writeMetadata(FIXTURES.basic.pdf(), { info: { Author: null, Title: '' } }));
    assert.equal(m.info.Author, undefined);
    assert.equal(m.info.Title, undefined);
    assert.equal(m.xmpFields['dc:creator'], undefined);
    assert.equal(m.info.Producer, 'OldProducer Lib 2.1');
  });

  test('removeAll plus new values starts from nothing', () => {
    const out = writeMetadata(FIXTURES.custom.pdf(), { removeAll: true, info: { Author: 'Fresh' } });
    const m = readMetadata(out);
    assert.deepEqual(m.info, { Author: 'Fresh' });
    assertAgree(m);
    assertAbsent(out, FIXTURES.custom.old);
  });

  test('dates: Date objects, ISO strings with and without zone, PDF date strings', () => {
    const d = new Date(Date.UTC(2020, 0, 2, 3, 4, 5));
    const m = readMetadata(writeMetadata(FIXTURES.basic.pdf(), { info: { CreationDate: d, ModDate: "D:20210102030405-07'30'" } }));
    assert.equal(new Date(m.info.CreationDate).getTime(), d.getTime());
    assert.equal(m.info.ModDate, '2021-01-02T03:04:05-07:30');
    assert.equal(m.xmpFields['xmp:ModifyDate'], '2021-01-02T03:04:05-07:30');
    const z = readMetadata(writeMetadata(FIXTURES.basic.pdf(), { info: { ModDate: '2021-05-06T07:08:09Z' } }));
    assert.equal(z.raw.ModDate, 'D:20210506070809Z');
    assert.equal(z.info.ModDate, '2021-05-06T07:08:09Z');
    assert.throws(() => writeMetadata(FIXTURES.basic.pdf(), { info: { ModDate: 'last tuesday' } }), TypeError);
  });

  test('non-ASCII values are written as UTF-16BE hex strings', () => {
    const out = writeMetadata(FIXTURES.basic.pdf(), { info: { Author: 'Jürgen Müller', Title: 'Plain' } });
    const s = latin1(out);
    assert.match(s, /\/Author <FEFF004A00FC0072/);
    assert.match(s, /\/Title \(Plain\)/);
  });

  test('strings with parentheses and backslashes round-trip', () => {
    const v = 'a (b) \\c) ((d';
    assert.equal(readMetadata(writeMetadata(FIXTURES.basic.pdf(), { info: { Title: v } })).info.Title, v);
  });

  test('characters outside the BMP round-trip', () => {
    const v = 'Notes 🦄 𝔘';
    const m = readMetadata(writeMetadata(FIXTURES.basic.pdf(), { info: { Title: v } }));
    assert.equal(m.info.Title, v);
    assert.equal(m.xmpFields['dc:title'], v);
  });

  test('a fresh document /ID is written', () => {
    const a = latin1(writeMetadata(FIXTURES.basic.pdf(), {}));
    const b = latin1(writeMetadata(FIXTURES.basic.pdf(), {}));
    const id = (s) => /\/ID \[<([0-9A-F]{32})> <([0-9A-F]{32})>\]/.exec(s);
    assert.ok(id(a));
    assert.notEqual(id(a)[1], id(b)[1]);
    assert.notEqual(id(a)[1], '0123456789ABCDEF0123456789ABCDEF');
  });

  test('keepNestedXmp keeps page-level XMP; xmp:false writes no packet', () => {
    const kept = writeMetadata(FIXTURES.xmp.pdf(), { keepNestedXmp: true });
    assert.ok(findValue(kept, 'Page Level Person').length);
    const none = writeMetadata(FIXTURES.xmp.pdf(), { xmp: false });
    assert.equal(readMetadata(none).xmp, null);
    assert.equal(readMetadata(none).info.Author, 'Xmp Only Person');
  });

  test('keepPieceInfo keeps app private data and /LastModified', () => {
    const kept = writeMetadata(FIXTURES.appdata.pdf(), { keepPieceInfo: true, info: { Author: 'x' } });
    assert.ok(findValue(kept, 'secret-plan.ai').length);
    assert.match(latin1(kept), /\/LastModified/);
  });

  test('encrypted input: read says so, write refuses with a clear error', () => {
    const m = readMetadata(encryptedPdf());
    assert.equal(m.encrypted, true);
    assert.throws(() => writeMetadata(encryptedPdf(), { info: { Author: 'x' } }), (err) => {
      assert.ok(err instanceof EncryptedPDFError);
      assert.equal(err.code, 'ENCRYPTED');
      assert.match(err.message, /encrypted/i);
      return true;
    });
  });

  test('signed input: read reports signed, write is allowed', () => {
    const input = signedPdf();
    assert.equal(readMetadata(input).signed, true);
    assert.equal(readMetadata(FIXTURES.basic.pdf()).signed, false);
    const out = writeMetadata(input, { info: { Author: 'Someone Else' } });
    assert.equal(readMetadata(out).info.Author, 'Someone Else');
    assert.equal(readMetadata(out).signed, true);
  });

  test('not a PDF: a clear error', () => {
    assert.throws(() => readMetadata(new TextEncoder().encode('hello world')), /not a PDF/);
  });

  test('broken xref offsets: the file is rebuilt by scanning, and written cleanly', async () => {
    const input = FIXTURES.basic.pdf();
    const s = latin1(input).replace(/startxref\n\d+/, 'startxref\n999999');
    const broken = new Uint8Array(Buffer.from(s, 'latin1'));
    const m = readMetadata(broken);
    assert.equal(m.repaired, true);
    assert.equal(m.info.Author, 'Alice Oldauthor');
    const out = writeMetadata(broken, { info: changesFor('basic') });
    assertAbsent(out, FIXTURES.basic.old);
    assert.deepEqual((await pdfjsRead(out)).text, FIXTURES.basic.text);
  });
});
