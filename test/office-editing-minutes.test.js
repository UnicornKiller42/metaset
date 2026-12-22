// The minutes spent editing (TotalTime in docProps/app.xml) is a whole
// number in Office's schema, and Word says a file with anything else there
// is damaged. Any text typed into the box was written as it was, so the copy
// held <TotalTime>about 30</TotalTime>. Such a value is now refused, as an
// OpenDocument revision number is, and the line names the box. The file is
// built here from a few strings.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { writeOfficeMetadata } from '../src/office.js';
import { openFile, saveErrorText } from '../src/ui-formats.js';
import * as m from '../src/ui-model.js';

const docx = () => writeZip([
  { name: '[Content_Types].xml', data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>', method: 8 },
  { name: '_rels/.rels', data: '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>', method: 8 },
  { name: 'word/document.xml', data: '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>', method: 8 },
  { name: 'docProps/app.xml', data: '<?xml version="1.0"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Template>Normal.dotm</Template><TotalTime>731</TotalTime><Pages>1</Pages></Properties>', method: 8 },
]);

async function saveLine(value) {
  const doc = await openFile('letter.docx', docx());
  const fields = m.fieldList(doc.kind, doc.values);
  const initial = m.formFromValues(fields, doc.values);
  const form = structuredClone(initial);
  form.TotalTime = value;
  try {
    return doc.write(m.changesForSave(fields, initial, form));
  } catch (err) {
    return saveErrorText(err);
  }
}

test('minutes spent editing that are not a whole number name the box', async () => {
  for (const v of ['about 30', '1.5', '30 min', '3000000000']) {
    assert.equal(await saveLine(v), "metaset couldn't write the new copy: Minutes spent editing takes only a whole number, such as 90. Change it or empty the box, and save again.", v);
  }
});

test('a whole number or an empty box writes the copy', async () => {
  for (const [v, want] of [['90', '<TotalTime>90</TotalTime>'], [' 12 ', '<TotalTime> 12 </TotalTime>'], ['', null]]) {
    const out = await saveLine(v);
    assert.ok(out instanceof Uint8Array, JSON.stringify(v));
    const app = new TextDecoder().decode(readZip(out).entries.find((e) => e.name === 'docProps/app.xml').read());
    if (want) assert.ok(app.includes(want), app);
    else assert.doesNotMatch(app, /TotalTime/);
  }
});

test('the writer refuses it too', () => {
  assert.throws(() => writeOfficeMetadata(docx(), { app: { TotalTime: 'about 30' } }), /TotalTime: not a whole number: about 30/);
  assert.ok(writeOfficeMetadata(docx(), { app: { TotalTime: '0' } }) instanceof Uint8Array);
});

test('the whole int range fits, down to -2147483648', () => {
  for (const v of ['-2147483648', '2147483647']) {
    assert.ok(writeOfficeMetadata(docx(), { app: { TotalTime: v } }) instanceof Uint8Array, v);
  }
  for (const v of ['-2147483649', '2147483648']) {
    assert.throws(() => writeOfficeMetadata(docx(), { app: { TotalTime: v } }), /TotalTime: not a whole number/, v);
  }
});
