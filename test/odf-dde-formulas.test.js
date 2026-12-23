// A Calc cell that reads another document by DDE names that document twice:
// in its table:dde-link (office:dde-topic) and in its own formula,
// of:=DDE("soffice";"/Users/qmarlowe/Budget/Q4.ods";"Sheet1.A1"). Remove
// everything shortened the first and left the full path in the formula,
// so the user's folders stayed in the copy and the two no longer matched.
// Now the topic in a DDE formula is reported and shortened the same way.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"';
const ODS = 'application/vnd.oasis.opendocument.spreadsheet';
const cell = (f) => `<table:table-cell table:formula="${f}" office:value-type="float" office:value="1"/>`;
const BODY = '<office:spreadsheet><table:table table:name="Sheet1"><table:table-row>'
  + cell('of:=DDE(&quot;soffice&quot;;&quot;/Users/qmarlowe/Budget/Q4.ods&quot;;&quot;Sheet1.A1&quot;)*2')
  + cell('of:=DDE(&quot;soffice&quot;; &quot;C:\\Users\\quinn.marlowe\\Rates &amp; Fees.ods&quot;; &quot;Sheet1.B2&quot;)')
  + cell('of:=DDE(&quot;soffice&quot;;&quot;Rates.ods&quot;;&quot;A1&quot;)+[.A2]')
  + cell('of:=SUM([.A1:.A3])')
  + '</table:table-row></table:table><table:dde-links>'
  + '<table:dde-link><office:dde-source office:dde-application="soffice" office:dde-topic="/Users/qmarlowe/Budget/Q4.ods" office:dde-item="Sheet1.A1"/><table:table/></table:dde-link>'
  + '</table:dde-links></office:spreadsheet>';
const input = writeZip([
  { name: 'mimetype', data: ODS, method: 0 },
  { name: 'content.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body>${BODY}</office:body></office:document-content>` },
]);
const part = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'content.xml').read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

test('the documents DDE formulas read from are reported with the DDE link', () => {
  const w = note(input);
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 3);
  assert.deepEqual(w.targets, ['/Users/qmarlowe/Budget/Q4.ods', 'C:\\Users\\quinn.marlowe\\Rates & Fees.ods']);
});

test('Remove everything shortens the topic in a DDE formula as in its DDE link', () => {
  const c = part(writeOdfMetadata(input, {}, { removeAll: true }));
  assert.ok(!c.includes('qmarlowe') && !c.includes('quinn.marlowe'), c);
  assert.ok(c.includes('table:formula="of:=DDE(&quot;soffice&quot;;&quot;Q4.ods&quot;;&quot;Sheet1.A1&quot;)*2"'), c);
  assert.ok(c.includes('table:formula="of:=DDE(&quot;soffice&quot;; &quot;Rates &amp; Fees.ods&quot;; &quot;Sheet1.B2&quot;)"'), c);
  assert.ok(c.includes('table:formula="of:=DDE(&quot;soffice&quot;;&quot;Rates.ods&quot;;&quot;A1&quot;)+[.A2]"'), c);
  assert.ok(c.includes('office:dde-topic="Q4.ods"'), c);
  assert.equal(note(writeOdfMetadata(input, {}, { removeAll: true })), undefined);
});

test('an ordinary save keeps DDE formulas byte for byte', () => {
  assert.equal(part(writeOdfMetadata(input, { title: 'Q4' })), part(input));
});
