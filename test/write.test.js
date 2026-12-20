// The guarantees that matter most: after writeMetadata the old values are
// gone from every byte (compressed streams included), Info and XMP agree,
// pdf.js still reads the same pages and text, and "remove everything"
// leaves nothing behind.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata, EncryptedPDFError } from '../src/pdf.js';
import { FIXTURES, encryptedPdf, signedPdf } from './fixtures.js';
import { assertAbsent, findValue, pdfjsRead, makePdf, pages } from './helpers.js';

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

  test('a figure pdfTeX or LuaTeX embedded keeps none of its own Info (PTEX.InfoDict, PTEX.FileName)', async () => {
    // pdfTeX and LuaTeX copy an included PDF figure's Info dictionary and its
    // file name onto the Form XObject that draws it.
    const content = 'q /Fm1 Do Q BT /F1 12 Tf 72 700 Td (Figure page) Tj ET';
    const form = 'q 0 0 1 rg 0 0 50 50 re f Q';
    const objects = [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
      [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << /Fm1 5 0 R >> /Font << /F1 7 0 R >> >> >>'],
      [4, `<< /Length ${content.length} >>\nstream\n${content}\nendstream`],
      [5, `<< /Type /XObject /Subtype /Form /BBox [0 0 50 50] /PTEX.FileName (/home/jroe/thesis/figures/plot-draft.pdf) /PTEX.PageNumber 1 /PTEX.InfoDict 6 0 R /Length ${form.length} >>\nstream\n${form}\nendstream`],
      [6, '<< /Producer (pdfTeX-1.40.25) /Author (Jane Figureauthor) /CreationDate (D:20230101120000Z) >>'],
      [7, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'],
      [8, '<< /Title (Thesis) /Author (Jane Figureauthor) >>'],
    ];
    let src = '%PDF-1.5\n';
    const offs = [];
    for (const [n, body] of objects) {
      offs.push(src.length);
      src += `${n} 0 obj\n${body}\nendobj\n`;
    }
    const xrefAt = src.length;
    src += `xref\n0 9\n0000000000 65535 f \n${offs.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}`;
    src += `trailer\n<< /Size 9 /Root 1 0 R /Info 8 0 R >>\nstartxref\n${xrefAt}\n%%EOF\n`;
    const input = Buffer.from(src, 'latin1');
    const meta = readMetadata(input);
    assert.equal(meta.info.Author, 'Jane Figureauthor');
    assert.equal(meta.repaired, false);

    for (const out of [writeMetadata(input, { removeAll: true }), writeMetadata(input, { info: { Author: 'New Person' } })]) {
      assertAbsent(out, ['Jane Figureauthor', 'pdfTeX-1.40.25', 'plot-draft.pdf', 'jroe']);
      const back = await pdfjsRead(out);
      assert.equal(back.pages, 1);
      assert.deepEqual(back.text, ['Figure page']);
      assert.match(latin1(out), /\/Subtype \/Form/);
    }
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

  test('signed input: read reports signed, write is allowed and leaves the signature out', () => {
    const input = signedPdf();
    assert.equal(readMetadata(input).signed, true);
    assert.equal(readMetadata(FIXTURES.basic.pdf()).signed, false);
    const out = writeMetadata(input, { info: { Author: 'Someone Else' } });
    assert.equal(readMetadata(out).info.Author, 'Someone Else');
    assert.equal(readMetadata(out).signed, false);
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

  test('an indirect /Length is written direct and its number object is left out; a second save is the same', async () => {
    const content = 'BT /F1 24 Tf 72 700 Td (Indirect length) Tj ET';
    const ps = pages(['x']).map(([n, b]) => (n === 4 ? [n, `<< /Length 9 0 R >>\nstream\n${content}\nendstream`] : [n, b]));
    const input = makePdf([{ objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...ps, [9, String(content.length)]], trailer: '/Root 1 0 R' }]);
    const once = writeMetadata(input, { removeAll: true, trailerId: false });
    assert.match(latin1(once), new RegExp(`/Length ${content.length}\\b`));
    assert.doesNotMatch(latin1(once), /\d+ 0 obj\s*\d+\s*endobj/, 'no object holding only a number');
    assert.deepEqual(Buffer.from(writeMetadata(once, { removeAll: true, trailerId: false })), Buffer.from(once));
    assert.deepEqual((await pdfjsRead(once)).text, ['Indirect length']);
  });
});
