// An XFA form (/AcroForm /XFA) is a set of XML packets, and Designer and
// LiveCycle write an <x:xmpmeta> packet among them: a second copy of the
// document's XMP, with its creator, app and dates. The writer rebuilt the
// document's own XMP but copied the XFA packets as they were, so a name
// the document's XMP held stayed in the copy, also with Remove everything.
// The xmpmeta packet now goes like the other nested XMP packets (kept with
// keepNestedXmp), and a note says so; the other packets stay byte for
// byte. A form whose XFA is one stream (the packets not split out) keeps
// it, and the note says so instead.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { PDFDocument } from '../src/document.js';
import { PDFDict, PDFStream } from '../src/objects.js';
import { checkGone } from '../src/verify.js';
import { hiddenNotes } from '../src/ui-formats.js';
import * as m from '../src/ui-model.js';
import { makePdf, stream, findValue, pdfjsRead } from './helpers.js';

const NAME = 'Jane Doe';
const TOOL = 'Designer 6.5';
const xmp = `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/"><dc:creator><rdf:Seq><rdf:li>${NAME}</rdf:li></rdf:Seq></dc:creator><xmp:CreatorTool>${TOOL}</xmp:CreatorTool></rdf:Description></rdf:RDF></x:xmpmeta>`;
const packet = `<?xpacket begin="\xef\xbb\xbf" id="W5M0MpCehiHzreSzNTczkc9d"?>${xmp}<?xpacket end="w"?>`;
const preamble = '<?xml version="1.0" encoding="UTF-8"?><xdp:xdp xmlns:xdp="http://ns.adobe.com/xdp/">';
const template = '<template xmlns="http://www.xfa.org/schema/xfa-template/2.8/"><subform name="form1"><field name="Name"/></subform></template>';
const postamble = '</xdp:xdp>';

// form: the /AcroForm value, when it is not written inline.
const base = (xfa, extra = [], form = `<< /Fields [] /XFA ${xfa} >>`) =>
  makePdf([
    {
      objects: [
        [1, `<< /Type /Catalog /Pages 2 0 R /Metadata 6 0 R /AcroForm ${form} >>`],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>'],
        [4, stream('', 'BT /F1 24 Tf 72 700 Td (Form page) Tj ET')],
        [5, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'],
        [6, stream('/Type /Metadata /Subtype /XML', packet)],
        [20, '<< /Title (Signup sheet) >>'],
        ...extra,
      ],
      trailer: '/Root 1 0 R /Info 20 0 R',
    },
  ]);

// The packets split out, as Designer writes them; the xmpmeta one compressed.
const split = () =>
  base('[(preamble) 30 0 R (template) 31 0 R (xmpmeta) 32 0 R (postamble) 33 0 R]', [
    [30, stream('', preamble)],
    [31, stream('', template)],
    [32, stream('', xmp, { flate: true })],
    [33, stream('', postamble)],
  ]);
// One stream with every packet.
const whole = () => base('30 0 R', [[30, stream('', preamble + template + xmp + postamble)]]);

const xfaOf = (bytes) => {
  const doc = new PDFDocument(bytes);
  const form = doc.resolve(doc.catalog.get('AcroForm'));
  assert.ok(form instanceof PDFDict, '/AcroForm stays');
  return { doc, xfa: doc.resolve(form.get('XFA')) };
};
const textOf = (doc, s) => Buffer.from(doc.decodeStream(doc.resolve(s))).toString('latin1');
const find = (bytes, type = 'xfa-xmp') => readMetadata(bytes).warnings.find((w) => w.type === type);
const kept = (bytes) => find(bytes, 'xfa-xmp-kept');
const noteOf = (w) => hiddenNotes([w], 'pdf')[0];

describe('XFA forms: the xmpmeta packet', () => {
  test('the input holds the name in the document XMP and in the XFA packet', () => {
    const input = split();
    assert.ok(findValue(input, NAME).length >= 2);
  });

  test('readMetadata reports the packet', () => {
    const w = find(split());
    assert.ok(w, 'xfa-xmp warning');
    assert.equal(w.count, 1);
    assert.equal(w.dropped, true);
    const note = hiddenNotes([w], 'pdf')[0];
    assert.match(note.text, /XFA/);
    assert.equal(note.dropped, true);
  });

  test('remove everything leaves the packet out and keeps the others byte for byte', async () => {
    const input = split();
    const before = readMetadata(input);
    const out = writeMetadata(input, { removeAll: true });
    // verify: the name the document's XMP held is gone from the copy.
    const items = m.oldValuesToCheck([], before.raw, {}, before.extra ?? [], before.older);
    const terms = [...new Set([NAME, TOOL, ...items.flatMap((i) => i.terms)])];
    for (const r of checkGone(out, terms)) assert.deepEqual(r.found, [], r.value);
    const { doc, xfa } = xfaOf(out);
    assert.ok(Array.isArray(xfa));
    assert.deepEqual(xfa.filter((_, i) => i % 2 === 0).map((s) => Buffer.from(s.bytes).toString('latin1')), ['preamble', 'template', 'postamble']);
    assert.deepEqual(xfa.filter((_, i) => i % 2).map((s) => textOf(doc, s)), [preamble, template, postamble]);
    assert.equal(find(out), undefined);
    const read = await pdfjsRead(out);
    assert.equal(read.text[0], 'Form page');
  });

  test('an ordinary save leaves it out too; keepNestedXmp keeps it', () => {
    const out = writeMetadata(split(), { info: { Title: 'New' } });
    assert.equal(xfaOf(out).xfa.length, 6);
    assert.equal(find(out), undefined);
    const kept = writeMetadata(split(), { keepNestedXmp: true, removeAll: true });
    assert.equal(xfaOf(kept).xfa.length, 8);
    assert.notDeepEqual(findValue(kept, NAME), []);
  });

  test('XFA in one stream is copied as it is, and the note says so', () => {
    assert.equal(find(whole()), undefined, 'nothing is left out');
    const w = kept(whole());
    assert.ok(w, 'xfa-xmp-kept warning');
    assert.equal(w.dropped, false);
    assert.equal(w.count, 1);
    const note = noteOf(w);
    assert.equal(note.dropped, false);
    assert.match(note.text, /stays in the new copy/);
    const out = writeMetadata(whole(), { removeAll: true });
    const { doc, xfa } = xfaOf(out);
    assert.ok(xfa instanceof PDFStream);
    assert.equal(textOf(doc, xfa), preamble + template + xmp + postamble);
    assert.ok(kept(out), 'still reported');
  });

  // Review of v1: a root-level xmpmeta packet next to a datasets packet
  // with XMP inside got one note, "kept, count 2", which was false for the
  // packet the copy no longer has.
  const datasets = `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><form1><Name>x</Name></form1></xfa:data>${xmp}</xfa:datasets>`;
  const mixed = () =>
    base('[(preamble) 30 0 R (xmpmeta) 32 0 R (datasets) 34 0 R (postamble) 33 0 R]', [
      [30, stream('', preamble)],
      [32, stream('', xmp)],
      [34, stream('', datasets)],
      [33, stream('', postamble)],
    ]);

  test('both kinds: the packet left out and the XMP kept get a note each, with their own counts', () => {
    const input = mixed();
    const gone = find(input);
    assert.ok(gone, 'xfa-xmp warning');
    assert.equal(gone.count, 1);
    assert.equal(gone.dropped, true);
    const goneNote = noteOf(gone);
    assert.equal(goneNote.dropped, true);
    assert.match(goneNote.text, /leaves this out of the new copy/);
    assert.doesNotMatch(goneNote.text, /stays|can't take it out/);
    const stays = kept(input);
    assert.ok(stays, 'xfa-xmp-kept warning');
    assert.equal(stays.count, 1);
    assert.equal(stays.dropped, false);
    const staysNote = noteOf(stays);
    assert.equal(staysNote.dropped, false);
    assert.match(staysNote.text, /^Another part of the form in this PDF \(XFA\) also holds/);
    assert.match(staysNote.text, /also/);
    assert.match(staysNote.text, /stays in the new copy/);

    const out = writeMetadata(input, { removeAll: true });
    const { doc, xfa } = xfaOf(out);
    assert.deepEqual(xfa.filter((_, i) => i % 2 === 0).map((s) => Buffer.from(s.bytes).toString('latin1')), ['preamble', 'datasets', 'postamble']);
    assert.deepEqual(xfa.filter((_, i) => i % 2).map((s) => textOf(doc, s)), [preamble, datasets, postamble]);
    assert.equal(find(out), undefined, 'the packet is gone');
    assert.equal(kept(out)?.count, 1, 'the datasets XMP is still reported');
  });

  test('an xmpmeta packet after an XML declaration, comments and PIs is still a packet of its own', () => {
    for (const lead of [
      '<?xml version="1.0"?>',
      '<?xml version="1.0" encoding="UTF-8"?>\n<!-- written by Designer -->\n',
      '\xef\xbb\xbf<?xml version="1.0"?>\r\n<?other pi?> <!-- a -- b -->\t' + '<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>\n',
    ]) {
      const input = base('[(preamble) 30 0 R (xmpmeta) 32 0 R (postamble) 33 0 R]', [
        [30, stream('', preamble)],
        [32, stream('', lead + xmp)],
        [33, stream('', postamble)],
      ]);
      assert.equal(find(input)?.count, 1, JSON.stringify(lead));
      assert.equal(kept(input), undefined, JSON.stringify(lead));
      const out = writeMetadata(input, { removeAll: true });
      assert.equal(xfaOf(out).xfa.length, 4);
      assert.deepEqual(findValue(out, NAME), []);
    }
  });

  test('text before the root that is not a declaration, comment or PI keeps it a packet with XMP inside', () => {
    const input = base('[(preamble) 30 0 R (xmpmeta) 32 0 R (postamble) 33 0 R]', [
      [30, stream('', preamble)],
      [32, stream('', `<!-- open comment <?pi?>${xmp}`)],
      [33, stream('', postamble)],
    ]);
    assert.equal(find(input), undefined);
    assert.equal(kept(input)?.count, 1);
  });

  test('an indirect /AcroForm and an indirect XFA array', () => {
    const input = base('', [
      [30, stream('', preamble)],
      [31, stream('', template)],
      [32, stream('', xmp, { flate: true })],
      [33, stream('', postamble)],
      [40, '<< /Fields [] /XFA 41 0 R >>'],
      [41, '[(preamble) 30 0 R (template) 31 0 R (xmpmeta) 32 0 R (postamble) 33 0 R]'],
    ], '40 0 R');
    assert.equal(find(input)?.count, 1);
    const out = writeMetadata(input, { removeAll: true });
    const { doc, xfa } = xfaOf(out);
    assert.deepEqual(xfa.filter((_, i) => i % 2).map((s) => textOf(doc, s)), [preamble, template, postamble]);
    assert.deepEqual(findValue(out, NAME), []);
    assert.equal(find(out), undefined);
    const kept2 = writeMetadata(input, { keepNestedXmp: true });
    assert.equal(xfaOf(kept2).xfa.length, 8);
  });

  test('a packet that can\'t be read gets a note and is copied as it is', () => {
    const bad = Buffer.from('not deflate data at all', 'latin1');
    const input = base('[(preamble) 30 0 R (xmpmeta) 32 0 R (datasets) 35 0 R (postamble) 33 0 R]', [
      [30, stream('', preamble)],
      [32, stream('', xmp)],
      [35, Buffer.concat([Buffer.from(`<< /Filter /FlateDecode /Length ${bad.length} >>\nstream\n`, 'latin1'), bad, Buffer.from('\nendstream', 'latin1')])],
      [33, stream('', postamble)],
    ]);
    assert.equal(find(input)?.count, 1);
    const w = kept(input);
    assert.ok(w, 'xfa-xmp-kept warning');
    assert.equal(w.count, 0);
    assert.equal(w.unreadable, 1);
    const note = noteOf(w);
    assert.match(note.text, /An XFA packet of the form couldn't be read/);
    assert.doesNotMatch(note.text, /holds? XMP/);
    const out = writeMetadata(input, { removeAll: true });
    const { xfa } = xfaOf(out);
    assert.deepEqual(xfa.filter((_, i) => i % 2 === 0).map((s) => Buffer.from(s.bytes).toString('latin1')), ['preamble', 'datasets', 'postamble']);
    assert.equal(kept(out)?.unreadable, 1);
  });

  test('a packet that is not XMP stays, whatever its name', () => {
    const input = base('[(preamble) 30 0 R (xmpmeta) 31 0 R (postamble) 33 0 R]', [
      [30, stream('', preamble)],
      [31, stream('', template)],
      [33, stream('', postamble)],
    ]);
    assert.equal(find(input), undefined);
    assert.equal(kept(input), undefined);
    assert.equal(xfaOf(writeMetadata(input, { removeAll: true })).xfa.length, 6);
  });
});
