// Layers (optional content groups) can name the app that made them:
// Illustrator writes /Usage << /CreatorInfo << /Creator (Adobe Illustrator
// 27.0) /Subtype /Artwork >> >> on each one. The writer drops /CreatorInfo
// with the other app private data (as /PieceInfo) and keeps every other
// /Usage entry, which says how the layer prints and shows.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFDict } from '../src/objects.js';
import { checkGone } from '../src/verify.js';
import { hiddenNotes } from '../src/ui-formats.js';
import * as m from '../src/ui-model.js';
import { makePdf, stream, findValue, pdfjsRead } from './helpers.js';

const APP = 'Adobe Illustrator 27.0';
const OTHER = 'LayerMaker 3.1';

// OCG 10: on the page (content /OC) and in /OCProperties, with a direct
// /Usage holding CreatorInfo and Print. OCG 11: only in /OCProperties, its
// /Usage indirect (12) and holding nothing but CreatorInfo.
const layered = () =>
  makePdf([
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [10 0 R 11 0 R] /D << /Order [10 0 R 11 0 R] /ON [10 0 R 11 0 R] >> >> >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> /Properties << /MC0 10 0 R >> >> /Contents 4 0 R >>'],
        [4, stream('', '/OC /MC0 BDC BT /F1 24 Tf 72 700 Td (Layer page) Tj ET EMC')],
        [5, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'],
        [10, `<< /Type /OCG /Name (Layer 1) /Usage << /CreatorInfo << /Creator (${APP}) /Subtype /Artwork >> /Print << /PrintState /OFF >> >> >>`],
        [11, '<< /Type /OCG /Name (Layer 2) /Usage 12 0 R >>'],
        [12, `<< /CreatorInfo << /Creator (${OTHER}) /Subtype /Technical >> >>`],
        [20, `<< /Title (Map) /Creator (${APP}) >>`],
      ],
      trailer: '/Root 1 0 R /Info 20 0 R',
    },
  ]);

const ocgs = (bytes) => {
  const doc = new PDFDocument(bytes);
  const props = doc.resolve(doc.catalog.get('OCProperties'));
  assert.ok(props instanceof PDFDict, '/OCProperties stays');
  return { doc, props, list: doc.resolve(props.get('OCGs')).map((r) => doc.resolve(r)) };
};

describe('layers: the app named in /Usage /CreatorInfo', () => {
  test('the input holds both app names', () => {
    const input = layered();
    for (const v of [APP, OTHER]) assert.notDeepEqual(findValue(input, v), [], v);
  });

  test('readMetadata warns about them', () => {
    const w = readMetadata(layered()).warnings.find((x) => x.type === 'layer-creator-info');
    assert.ok(w, 'layer-creator-info warning');
    assert.equal(w.count, 2);
    assert.equal(w.dropped, true);
    assert.deepEqual(w.names, [APP, OTHER]);
    const note = hiddenNotes([w], 'pdf')[0];
    assert.match(note.text, /2 layers/);
    assert.match(note.text, /Adobe Illustrator 27\.0/);
    assert.equal(note.dropped, true);
  });

  test('remove everything drops CreatorInfo and keeps the layers and Print', async () => {
    const input = layered();
    const before = readMetadata(input);
    const out = writeMetadata(input, { removeAll: true });
    const { doc, props, list } = ocgs(out);
    assert.equal(list.length, 2);
    assert.ok(doc.resolve(props.get('D')) instanceof PDFDict, '/D stays');
    const [a, b] = list;
    assert.equal(a.nameOf('Type'), 'OCG');
    const usage = doc.resolve(a.get('Usage'));
    assert.ok(usage instanceof PDFDict);
    assert.deepEqual(usage.keys(), ['Print']);
    assert.equal(doc.resolve(usage.get('Print')).nameOf('PrintState'), 'OFF');
    assert.equal(b.nameOf('Type'), 'OCG');
    assert.equal(b.has('Usage'), false, 'an empty /Usage goes');
    // The page still marks its content with the same layer.
    const page = doc.resolve(doc.resolve(doc.resolve(doc.catalog.get('Pages')).get('Kids'))[0]);
    const mc0 = doc.resolve(page.get('Resources')).get('Properties');
    assert.equal(doc.resolve(doc.resolve(mc0).get('MC0')), a);
    assert.deepEqual(readMetadata(out).warnings.map((w) => w.type), []);
    // verify: nothing of the app names is found, as the app checks it.
    const items = m.oldValuesToCheck([], before.raw, {}, [], before.older);
    const terms = [...new Set([APP, OTHER, ...items.flatMap((i) => i.terms)])];
    assert.ok(terms.includes(APP));
    for (const r of checkGone(out, terms)) assert.deepEqual(r.found, [], r.value === APP || r.value === OTHER ? r.value : 'an old value');
    const read = await pdfjsRead(out);
    assert.equal(read.pages, 1);
    assert.equal(read.text[0], 'Layer page');
  });

  test('an ordinary save drops it too; keepPieceInfo keeps it', () => {
    const out = writeMetadata(layered(), { info: { Creator: null } });
    for (const v of [APP, OTHER]) assert.deepEqual(findValue(out, v), [], v);
    const kept = writeMetadata(layered(), { keepPieceInfo: true, info: { Creator: null } });
    for (const v of [APP, OTHER]) assert.notDeepEqual(findValue(kept, v), [], v);
    const { doc, list } = ocgs(kept);
    assert.ok(doc.resolve(doc.resolve(list[0].get('Usage')).get('CreatorInfo')) instanceof PDFDict);
  });
});
