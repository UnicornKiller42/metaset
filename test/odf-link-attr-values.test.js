// Links in content.xml are found by their attribute: xlink:href, a DDE
// link's office:dde-topic, a cell's table:formula. Text in another
// attribute's value can look like one of these, such as a cell's string
// value that reads formula='DDE("soffice";"C:\...\Q4.ods";"A1")'. That text
// was taken for an attribute: Remove everything rewrote it with double
// quotes inside the double-quoted value, which ended the value early, and
// the saved content.xml was no longer XML. Now attributes are read one after
// another, so only real ones count, and such text stays as it is.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
  + 'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODS = 'application/vnd.oasis.opendocument.spreadsheet';
const pkg = (body) => writeZip([
  { name: 'mimetype', data: ODS, method: 0 },
  { name: 'content.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>` },
]);
const part = (bytes) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === 'content.xml').read());
const note = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
const removeAll = (bytes) => writeOdfMetadata(bytes, {}, { removeAll: true });
// The start tags of a part, each checked to hold only name="value" pairs.
const wellFormedTags = (xml) => {
  for (const [tag] of xml.matchAll(/<[\w.:-]+(?:[^<>"']|"[^"]*"|'[^']*')*>/g)) {
    assert.match(tag, /^<[\w.:-]+(?:\s+[\w.:-]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*\/?>$/, tag);
  }
};

// A cell whose string value holds attr='value' as text; a link (text:a) and
// a DDE link (office:dde-source) with such text in a value of their own.
const LOOKS_LIKE = (attr, value) => `<table:table-cell office:value-type="string" office:string-value="note ${attr}='${value}' end"><text:p>x</text:p></table:table-cell>`;
const IN_LINK = (value) => `<table:table-cell><text:p><text:a xlink:type="simple" office:name="note xlink:href='${value}' end" xlink:href="Q4.ods">x</text:a></text:p></table:table-cell>`;
const IN_DDE = (value) => `<table:table-cell/></table:table-row></table:table><table:dde-links><table:dde-link><office:dde-source office:dde-application="soffice" office:dde-item="note office:dde-topic='${value}' end" office:dde-topic="Q4.ods"/><table:table/></table:dde-link></table:dde-links><table:table table:name="Sheet2"><table:table-row><table:table-cell/>`;
const DDE_TEXT = 'DDE(&quot;soffice&quot;;&quot;C:\\Users\\jdoe\\Q4.ods&quot;;&quot;A1&quot;)';
const table = (cells) => `<table:table table:name="Sheet1"><table:table-row>${cells}</table:table-row></table:table>`;

test('text that looks like a formula, a DDE topic or a link in a value is no link', () => {
  for (const cell of [LOOKS_LIKE('table:formula', `of:=${DDE_TEXT}`), LOOKS_LIKE('formula', DDE_TEXT),
    IN_DDE('C:\\Users\\jdoe\\Q4.ods'), IN_LINK('file:///D:/Work/jdoe/Q4.ods')]) {
    const input = pkg(table(cell));
    assert.equal(note(input), undefined, cell);
    const c = part(removeAll(input));
    wellFormedTags(c);
    assert.equal(c, part(input), cell);
  }
});

test('the real formula and DDE link next to such text are still shortened', () => {
  const body = table(LOOKS_LIKE('formula', DDE_TEXT)
    + `<table:table-cell table:formula="of:=${DDE_TEXT}*2" office:value-type="float" office:value="1"/>`)
    + '<table:dde-links><table:dde-link><office:dde-source office:dde-application="soffice" office:dde-topic="C:\\Users\\jdoe\\Q4.ods" office:dde-item="A1"/><table:table/></table:dde-link></table:dde-links>';
  const input = pkg(body);
  const w = note(input);
  assert.ok(w, 'no local-file-links note');
  assert.deepEqual(w.targets, ['C:\\Users\\jdoe\\Q4.ods']);
  const c = part(removeAll(input));
  wellFormedTags(c);
  assert.ok(c.includes(`office:string-value="note formula='${DDE_TEXT}' end"`), 'the string value stays');
  assert.ok(c.includes('table:formula="of:=DDE(&quot;soffice&quot;;&quot;Q4.ods&quot;;&quot;A1&quot;)*2"'), c);
  assert.ok(c.includes('office:dde-topic="Q4.ods"'), c);
});
