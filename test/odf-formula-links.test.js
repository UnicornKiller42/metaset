// A Calc formula can name a file on the author's computer in more places
// than a cell's DDE() call: the address in HYPERLINK("file:///D:/Work/jdoe/
// Q4.ods";"Q4"), and a DDE() call in a named expression (table:expression),
// a validity condition (table:condition) or a conditional format
// (calcext:value on calcext:condition, style:condition on style:map). These
// were neither reported nor shortened, so the folders stayed in the copy.
// Now they get the local file links note and Remove everything shortens
// them to the file name, as for a DDE() call in a cell.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
  + 'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
  + 'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"';
const ODS = 'application/vnd.oasis.opendocument.spreadsheet';
const pkg = (styles, body) => writeZip([
  { name: 'mimetype', data: ODS, method: 0 },
  { name: 'content.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>` },
]);
const part = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'content.xml').read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
const removeAll = (bytes) => writeOdfMetadata(bytes, {}, { removeAll: true });
const q = (s) => `&quot;${s}&quot;`;
const cell = (f) => `<table:table-cell table:formula="${f}" office:value-type="string" office:string-value="x"><text:p>x</text:p></table:table-cell>`;
const table = (cells) => `<table:table table:name="Sheet1"><table:table-row>${cells}</table:table-row></table:table>`;

test('a local address in a HYPERLINK formula is reported and shortened', () => {
  const input = pkg('', table(cell(`of:=HYPERLINK(${q('file:///D:/Work/jdoe/Q4.ods#Sheet1.A1')};${q('Q4')})`)
    + cell(`of:=HYPERLINK(${q('C:\\Users\\jdoe\\Rates &amp; Fees.ods')})`)
    + cell(`of:=HYPERLINK(${q('https://example.com/Q4.ods')};${q('web')})`)
    + cell(`of:=HYPERLINK(${q('Q4.ods')})&amp;[.A2]`)));
  const w = note(input);
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 2);
  assert.deepEqual(w.targets, ['C:\\Users\\jdoe\\Rates & Fees.ods', 'D:/Work/jdoe/Q4.ods#Sheet1.A1']);
  const c = part(removeAll(input));
  assert.ok(!c.includes('jdoe'), c);
  assert.ok(c.includes(`table:formula="of:=HYPERLINK(${q('Q4.ods#Sheet1.A1')};${q('Q4')})"`), c);
  assert.ok(c.includes(`table:formula="of:=HYPERLINK(${q('Rates &amp; Fees.ods')})"`), c);
  assert.ok(c.includes(`table:formula="of:=HYPERLINK(${q('https://example.com/Q4.ods')};${q('web')})"`), c);
  assert.ok(c.includes(`table:formula="of:=HYPERLINK(${q('Q4.ods')})&amp;[.A2]"`), c);
  assert.equal(note(removeAll(input)), undefined);
});

const DDE = (path) => `DDE(${q('soffice')};${q(path)};${q('A1')})`;
const STYLES = `<style:style style:name="ce1" style:family="table-cell"><style:map style:condition="is-true-formula(${DDE('D:/Work/jdoe/Map.ods')}&gt;0)" style:apply-style-name="Good" style:base-cell-address="Sheet1.A1"/></style:style>`;
const BODY = '<table:content-validations>'
  + `<table:content-validation table:name="val1" table:condition="of:is-true-formula(${DDE('C:\\Users\\jdoe\\Limits.ods')}&gt;0)" table:allow-empty-cell="true" table:base-cell-address="Sheet1.A1"/>`
  + '</table:content-validations>'
  + table(`<table:table-cell table:style-name="ce1" table:content-validation-name="val1" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell>`)
  + '<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Sheet1.A1:Sheet1.A1">'
  + `<calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is(${DDE('D:/Work/jdoe/Cond.ods')}&gt;0)" calcext:base-cell-address="Sheet1.A1"/>`
  + `<calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is(${DDE('Plain.ods')}&gt;0)" calcext:base-cell-address="Sheet1.A1"/>`
  + '</calcext:conditional-format></calcext:conditional-formats>'
  + '<table:named-expressions>'
  + `<table:named-expression table:name="Rate" table:base-cell-address="$Sheet1.$A$1" table:expression="of:${DDE('D:/Work/jdoe/Rate.ods')}"/>`
  + '<table:named-range table:name="Area" table:base-cell-address="$Sheet1.$A$1" table:cell-range-address="$Sheet1.$A$1:.$B$2"/>'
  + '</table:named-expressions>';

test('a DDE() call in a named expression, validity or conditional format is reported and shortened', () => {
  const input = pkg(STYLES, BODY);
  const w = note(input);
  assert.ok(w, 'no local-file-links note');
  assert.equal(w.count, 4);
  assert.deepEqual(w.targets, ['C:\\Users\\jdoe\\Limits.ods', 'D:/Work/jdoe/Cond.ods', 'D:/Work/jdoe/Map.ods', 'D:/Work/jdoe/Rate.ods']);
  const c = part(removeAll(input));
  assert.ok(!c.includes('jdoe'), c);
  assert.ok(c.includes(`style:condition="is-true-formula(${DDE('Map.ods')}&gt;0)"`), c);
  assert.ok(c.includes(`table:condition="of:is-true-formula(${DDE('Limits.ods')}&gt;0)"`), c);
  assert.ok(c.includes(`calcext:value="formula-is(${DDE('Cond.ods')}&gt;0)"`), c);
  assert.ok(c.includes(`calcext:value="formula-is(${DDE('Plain.ods')}&gt;0)"`), c);
  assert.ok(c.includes(`table:expression="of:${DDE('Rate.ods')}"`), c);
  assert.equal(note(removeAll(input)), undefined);
});

test('such text in a string value is no link, and an ordinary save keeps them byte for byte', () => {
  const text = `<table:table-cell office:value-type="string" office:string-value="expression='HYPERLINK(${q('C:\\Users\\jdoe\\Q4.ods')})'"><text:p>x</text:p></table:table-cell>`;
  const plain = pkg('', table(text));
  assert.equal(note(plain), undefined);
  assert.equal(part(removeAll(plain)), part(plain));
  const input = pkg(STYLES, BODY + table(cell(`of:=HYPERLINK(${q('file:///D:/Work/jdoe/Q4.ods')})`)));
  assert.equal(part(writeOdfMetadata(input, { title: 'Q4' })), part(input));
});
