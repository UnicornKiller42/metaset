// Digitally signed PDFs. A rewrite breaks the signature, so the new copy
// leaves signatures out: the signature dictionary (the signer's /Name,
// /Location, /Reason, /ContactInfo, signing time /M and the certificate in
// /Contents), /Perms, the /DSS validation data and /SigFlags. The signature
// field itself stays, unsigned, and other form values are kept.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFDict } from '../src/objects.js';
import { makePdf, pages, stream, findValue, assertAbsent, pdfjsRead } from './helpers.js';

const hex = (s) => Buffer.from(s, 'latin1').toString('hex').toUpperCase();
const CERT = 'CN=Jana Signer, E=jana.signer@example.org';
const LEAKS = ['Jana Signer', 'Signerstadt', 'Approved by me', '+49 30 5550123', '20261201090000', hex('jana.signer@example.org'), 'Dss Cert Holder'];

const sigDict = `<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /ByteRange [0 10 20 30] /Contents <${hex(CERT)}> /Name (Jana Signer) /Location (Signerstadt) /Reason (Approved by me) /ContactInfo (+49 30 5550123) /M (D:20261201090000+01'00') >>`;

// A signed field on the page, a text field with a value, DocMDP permissions
// and a DSS with one certificate.
const signed = () =>
  makePdf([
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R 13 0 R] /SigFlags 3 >> /Perms << /DocMDP 11 0 R >> /DSS << /Certs [12 0 R] >> >>'],
        ...pages(['Signed contract']),
        [10, '<< /FT /Sig /T (Signature1) /V 11 0 R /Rect [0 0 0 0] /Subtype /Widget /P 3 0 R >>'],
        [11, sigDict],
        [12, stream('', 'Dss Cert Holder')],
        [13, '<< /FT /Tx /T (Name) /V (Typed Value) /Rect [0 0 0 0] /Subtype /Widget /P 3 0 R >>'],
      ],
      trailer: '/Root 1 0 R',
    },
  ]);

// The field type inherited: the signed field has no /FT of its own.
const inherited = () =>
  makePdf([
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R] /SigFlags 3 >> >>'],
        ...pages(['Signed form']),
        [10, '<< /FT /Sig /T (Signatures) /Kids [13 0 R] >>'],
        [11, sigDict],
        [13, '<< /Parent 10 0 R /T (Signature1) /V 11 0 R /Rect [0 0 0 0] /Subtype /Widget /P 3 0 R >>'],
      ],
      trailer: '/Root 1 0 R',
    },
  ]);

const fieldsOf = (bytes) => {
  const doc = new PDFDocument(bytes);
  const form = doc.resolve(doc.catalog.get('AcroForm'));
  return { doc, form, fields: doc.resolve(form.get('Fields')).map((r) => doc.resolve(r)) };
};

describe('signed PDFs: the copy leaves the signature out', () => {
  test('the input is signed and carries the signer data', () => {
    const input = signed();
    assert.equal(readMetadata(input).signed, true);
    for (const v of LEAKS) assert.notDeepEqual(findValue(input, v), [], v);
  });

  test('a plain save: no signer name, place, reason, contact, time or certificate', () => {
    const out = writeMetadata(signed(), { info: { Title: 'Contract' } });
    assertAbsent(out, LEAKS);
    assert.equal(readMetadata(out).signed, false);
    assert.equal(readMetadata(out).info.Title, 'Contract');
  });

  test('also with every other option on', () => {
    const out = writeMetadata(signed(), { removeAll: true, annotationAuthors: 'remove', removeEmbeddedFiles: true, removeJavaScript: true });
    assertAbsent(out, LEAKS);
  });

  test('the signature field stays, unsigned; other form values stay', () => {
    const out = writeMetadata(signed(), {});
    const { doc, form, fields } = fieldsOf(out);
    assert.equal(form.has('SigFlags'), false);
    assert.equal(doc.catalog.has('Perms'), false);
    assert.equal(doc.catalog.has('DSS'), false);
    const sig = fields.find((f) => f.nameOf('FT') === 'Sig');
    assert.ok(sig instanceof PDFDict);
    assert.equal(sig.has('V'), false);
    const tx = fields.find((f) => f.nameOf('FT') === 'Tx');
    assert.notDeepEqual(findValue(out, 'Typed Value'), []);
    assert.equal(tx.has('V'), true);
  });

  test('a signed field that inherits /FT /Sig from its parent', () => {
    const input = inherited();
    assert.equal(readMetadata(input).signed, true);
    const out = writeMetadata(input, {});
    assertAbsent(out, LEAKS.slice(0, 5));
    assert.equal(readMetadata(out).signed, false);
  });

  test('pdf.js opens the copy', async () => {
    const r = await pdfjsRead(writeMetadata(signed(), {}));
    assert.equal(r.pages, 1);
    assert.match(r.text[0], /Signed contract/);
  });

  test('what the signature shows on the page stays, and the note in the app says so', () => {
    const shown = makePdf([
      {
        objects: [
          [1, '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [10 0 R] /SigFlags 3 >> >>'],
          ...pages(['Signed contract']).map(([n, b]) => (n === 3 ? [n, b.replace('/Resources', '/Annots [10 0 R] /Resources')] : [n, b])),
          [10, '<< /FT /Sig /T (Signature1) /V 11 0 R /Rect [0 0 200 50] /Subtype /Widget /P 3 0 R /AP << /N 12 0 R >> >>'],
          [11, sigDict],
          [12, stream('/Type /XObject /Subtype /Form /BBox [0 0 200 50]', 'BT 2 30 Td (Digitally signed by Jana Signer) Tj ET')],
        ],
        trailer: '/Root 1 0 R',
      },
    ]);
    const out = writeMetadata(shown, {});
    assert.notDeepEqual(findValue(out, 'Digitally signed by Jana Signer'), []);
    assertAbsent(out, LEAKS.slice(1));
    const app = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
    assert.match(app, /signature field stays, unsigned, and so does what it shows on the page, which can include the signer’s name/);
  });
});
