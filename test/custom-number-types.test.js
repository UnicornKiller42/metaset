// A custom property in docProps/custom.xml keeps its type while a new value
// fits it, and becomes text otherwise. The check for vt:r8, vt:r4 and
// vt:decimal took anything JavaScript reads as a number, so 0x1F, 0b101
// and 0o17 were written as vt:r8, and 1e5 as vt:decimal, which takes no
// exponent. Word says such a file is damaged.
// A value now keeps the type only in the form XML Schema writes it.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { writeOfficeMetadata } from '../src/office.js';

const VT = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const prop = (pid, name, typed) => `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${name}">${typed}</property>`;
const docx = () => writeZip([
  { name: '[Content_Types].xml', data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>', method: 8 },
  { name: '_rels/.rels', data: '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>', method: 8 },
  { name: 'word/document.xml', data: '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>', method: 8 },
  { name: 'docProps/custom.xml', data: `<?xml version="1.0"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="${VT}">${prop(2, 'Price', '<vt:r8>1.5</vt:r8>')}${prop(3, 'Rate', '<vt:r4>0.25</vt:r4>')}${prop(4, 'Amount', '<vt:decimal>10.50</vt:decimal>')}</Properties>`, method: 8 },
]);
const typed = (changes) => {
  const out = writeOfficeMetadata(docx(), { custom: changes });
  const text = new TextDecoder().decode(readZip(out).entries.find((e) => e.name === 'docProps/custom.xml').read());
  return Object.fromEntries([...text.matchAll(/name="(\w+)"><vt:(\w+)>([^<]*)</g)].map((m) => [m[1], `${m[2]} ${m[3]}`]));
};

test('a number in hex, binary or octal makes an r8, r4 or decimal property text', () => {
  for (const v of ['0x1F', '0b101', '0o17']) {
    assert.deepEqual(typed({ Price: v, Rate: v, Amount: v }), { Price: `lpwstr ${v}`, Rate: `lpwstr ${v}`, Amount: `lpwstr ${v}` }, v);
  }
});

test('an exponent fits r8 and r4 but not decimal', () => {
  assert.deepEqual(typed({ Price: '1e5', Rate: '-2.5E-3', Amount: '1e5' }), { Price: 'r8 1e5', Rate: 'r4 -2.5E-3', Amount: 'lpwstr 1e5' });
});

test('numbers as XML Schema writes them keep their type', () => {
  assert.deepEqual(typed({ Price: '-12.75', Rate: '.5', Amount: '+3.' }), { Price: 'r8 -12.75', Rate: 'r4 .5', Amount: 'decimal +3.' });
  assert.deepEqual(typed({ Price: ' 42 ' }).Price, 'r8  42 ');
});
