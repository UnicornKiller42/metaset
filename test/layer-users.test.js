// A layer (optional content group) can say whom it is meant for:
// /Usage << /User << /Type /Ind /Name (Jane Doe) >> >>, where /Type is
// /Ind (a person), /Ttl (a job title) or /Org (an organisation) and /Name
// is one text or an array of them. The writer kept it on every save and no
// note named it. A note now names them, and Remove everything takes /User
// out; the layer, its /Name (which a reader shows in its layers panel) and
// the rest of /Usage stay.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFDict } from '../src/objects.js';
import { hiddenNotes, hiddenGone } from '../src/ui-formats.js';
import { makePdf, stream, findValue, pdfjsRead } from './helpers.js';

const ONE = 'Jane Doe';
const TWO = 'Rob Roe';
const ORG = 'Acme Field Office';

// OCG 10: a person, beside CreatorInfo and Print. OCG 11: an indirect
// /Usage (12) whose /User lists two names. OCG 13: no /User.
const layered = () =>
  makePdf([
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [10 0 R 11 0 R 13 0 R] /D << /Order [10 0 R 11 0 R 13 0 R] /ON [10 0 R 11 0 R 13 0 R] >> >> >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> /Properties << /MC0 10 0 R >> >> /Contents 4 0 R >>'],
        [4, stream('', '/OC /MC0 BDC BT /F1 24 Tf 72 700 Td (Layer page) Tj ET EMC')],
        [5, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'],
        [10, `<< /Type /OCG /Name (Notes) /Usage << /User << /Type /Ind /Name (${ONE}) >> /CreatorInfo << /Creator (Drawer 2) /Subtype /Artwork >> /Print << /PrintState /OFF >> >> >>`],
        [11, '<< /Type /OCG /Name (Review) /Usage 12 0 R >>'],
        [12, `<< /User << /Type /Org /Name [(${TWO}) (${ORG})] >> >>`],
        [13, '<< /Type /OCG /Name (Base) /Usage << /View << /ViewState /ON >> >> >>'],
        [20, '<< /Title (Map) >>'],
      ],
      trailer: '/Root 1 0 R /Info 20 0 R',
    },
  ]);

const ocgs = (bytes) => {
  const doc = new PDFDocument(bytes);
  const props = doc.resolve(doc.catalog.get('OCProperties'));
  return { doc, list: doc.resolve(props.get('OCGs')).map((r) => doc.resolve(r)) };
};
const find = (bytes) => readMetadata(bytes).warnings.find((w) => w.type === 'layer-users');

describe('layers: the people named in /Usage /User', () => {
  test('readMetadata names them', () => {
    const w = find(layered());
    assert.ok(w, 'layer-users warning');
    assert.equal(w.count, 2);
    assert.ok(!w.dropped);
    assert.deepEqual(w.names, [ONE, TWO, ORG]);
    const note = hiddenNotes([w], 'pdf')[0];
    assert.match(note.text, /2 layers/);
    assert.match(note.text, /Jane Doe/);
    assert.match(note.text, /Remove everything/);
    assert.equal(note.dropped, false);
  });

  test('an ordinary save keeps them', () => {
    const out = writeMetadata(layered(), { info: { Title: 'New' } });
    for (const v of [ONE, TWO, ORG]) assert.notDeepEqual(findValue(out, v), [], v);
    assert.ok(find(out));
  });

  test('remove everything takes /User out and keeps the layers', async () => {
    const input = layered();
    const out = writeMetadata(input, { removeAll: true });
    for (const v of [ONE, TWO, ORG]) assert.deepEqual(findValue(out, v), [], v);
    const { doc, list } = ocgs(out);
    assert.deepEqual(list.map((g) => Buffer.from(doc.resolve(g.get('Name')).bytes).toString('latin1')), ['Notes', 'Review', 'Base']);
    const usage = list.map((g) => doc.resolve(g.get('Usage')));
    assert.deepEqual(usage[0].keys(), ['Print']);
    assert.equal(list[1].has('Usage'), false, 'an empty /Usage goes');
    assert.ok(usage[2] instanceof PDFDict);
    assert.deepEqual(usage[2].keys(), ['View']);
    assert.equal(find(out), undefined);
    const before = hiddenNotes(readMetadata(input).warnings, 'pdf');
    const after = hiddenNotes(readMetadata(out).warnings, 'pdf');
    assert.ok(hiddenGone(before, after).includes('people named on layers'));
    const read = await pdfjsRead(out);
    assert.equal(read.text[0], 'Layer page');
  });

  test('keepPieceInfo keeps CreatorInfo, and Remove everything still takes /User', () => {
    const out = writeMetadata(layered(), { removeAll: true, keepPieceInfo: true });
    assert.deepEqual(findValue(out, ONE), []);
    const { doc, list } = ocgs(out);
    assert.deepEqual(doc.resolve(list[0].get('Usage')).keys(), ['CreatorInfo', 'Print']);
  });

  // Review of v1: a /User without a usable /Name gave "names the people
  // ... meant for." with nothing after it.
  test('a /User with no usable /Name: the note says so, and Remove everything still takes it', () => {
    const input = makePdf([
      {
        objects: [
          [1, '<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [10 0 R 11 0 R 13 0 R] /D << /ON [10 0 R 11 0 R 13 0 R] >> >> >>'],
          [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
          [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>'],
          [10, '<< /Type /OCG /Name (Notes) /Usage << /User << /Type /Ind >> /Print << /PrintState /OFF >> >> >>'],
          [11, '<< /Type /OCG /Name (Review) /Usage << /User << /Type /Org /Name () >> >> >>'],
          [13, '<< /Type /OCG /Name (Base) /Usage << /User << /Type /Ttl /Name [42 null] >> >> >>'],
        ],
        trailer: '/Root 1 0 R',
      },
    ]);
    const w = find(input);
    assert.ok(w, 'layer-users warning');
    assert.equal(w.count, 3);
    assert.deepEqual(w.names, []);
    const note = hiddenNotes([w], 'pdf')[0];
    assert.equal(note.text, '3 layers in this PDF have entries for the people or organisation they are meant for, without a name. “Remove everything” leaves this out and keeps the layers and their names.');
    assert.match(w.message, /^3 layers have entries for the people or organisation they are meant for \(\/Usage \/User\), without a name;/);
    const one = hiddenNotes([{ ...w, count: 1 }], 'pdf')[0];
    assert.match(one.text, /^A layer in this PDF has an entry for the people or organisation it is meant for, without a name\./);
    const out = writeMetadata(input, { removeAll: true });
    const { doc, list } = ocgs(out);
    assert.deepEqual(doc.resolve(list[0].get('Usage')).keys(), ['Print']);
    assert.equal(list[1].has('Usage'), false);
    assert.equal(list[2].has('Usage'), false);
    assert.equal(find(out), undefined);
  });
});
