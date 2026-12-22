// Word keeps the sources a document's citations point to (References >
// Manage Sources) in a custom XML part whose root is b:Sources, in the
// bibliography namespace. Without it the citations and the bibliography
// lose their sources, so "Remove everything" keeps that part, with its
// properties, relationship and content type, as it keeps a part content
// controls show. The authors named in the sources are document content and
// stay. Other custom XML parts still go, and the note says why one stays.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const B = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const ID1 = '{5A1B2C3D-0000-4000-8000-000000000001}';
const ID2 = '{8F2E7D1C-1111-4222-8333-444455556666}';
const OWNER = 'Fenna Holloway';
const CITED = 'Okonkwo';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const props = (id, uri) => `${XML}<ds:datastoreItem ds:itemID="${id}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs>${uri ? `<ds:schemaRef ds:uri="${uri}"/>` : ''}</ds:schemaRefs></ds:datastoreItem>`;
const itemRels = (n) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/customXmlProps" Target="itemProps${n}.xml"/></Relationships>`;
const ITEM1 = `${XML}<p:properties xmlns:p="http://schemas.microsoft.com/office/2006/metadata/properties"><documentManagement><Owner><UserInfo><DisplayName>${OWNER}</DisplayName></UserInfo></Owner></documentManagement></p:properties>`;
const SOURCES = `<?xml version="1.0"?><b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6" xmlns:b="${B}" xmlns="${B}"><b:Source><b:Tag>Oko19</b:Tag><b:SourceType>Book</b:SourceType><b:Guid>{0D9B0C3E-7A41-4E8B-9E1F-2B6F1C0A9D11}</b:Guid><b:Author><b:Author><b:NameList><b:Person><b:Last>${CITED}</b:Last><b:First>Adaeze</b:First></b:Person></b:NameList></b:Author></b:Author><b:Title>Harbour Ledgers</b:Title><b:Year>2019</b:Year></b:Source></b:Sources>`;
const CITATION = '<w:sdt><w:sdtPr><w:citation/></w:sdtPr><w:sdtContent><w:p><w:fldSimple w:instr=" CITATION Oko19 \\l 1033 "><w:r><w:t>(Okonkwo, 2019)</w:t></w:r></w:fldSimple></w:p></w:sdtContent></w:sdt>';

const docx = (extra = []) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>'
    + '<Override PartName="/customXml/itemProps2.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body>${CITATION}</w:body></w:document>`],
  ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/customXml" Target="../customXml/item1.xml"/><Relationship Id="rId2" Type="${R}/customXml" Target="../customXml/item2.xml"/></Relationships>`],
  ['customXml/item1.xml', ITEM1],
  ['customXml/itemProps1.xml', props(ID1)],
  ['customXml/_rels/item1.xml.rels', itemRels(1)],
  ['customXml/item2.xml', SOURCES],
  ['customXml/itemProps2.xml', props(ID2, B)],
  ['customXml/_rels/item2.xml.rels', itemRels(2)],
  ...extra,
]);

const textOf = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return e ? new TextDecoder().decode(e.read()) : null;
};
const customOf = (bytes) => readZip(bytes).entries.map((e) => e.name).filter((n) => /^customXml\//.test(n)).sort();

test('Remove everything keeps the bibliography sources part, with its properties, relationship and content type', () => {
  const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
  assert.deepEqual(customOf(out), ['customXml/_rels/item2.xml.rels', 'customXml/item2.xml', 'customXml/itemProps2.xml']);
  assert.equal(textOf(out, 'customXml/item2.xml'), SOURCES, 'the sources stay as they are, authors included');
  const ct = textOf(out, '[Content_Types].xml');
  assert.ok(ct.includes('/customXml/itemProps2.xml') && !ct.includes('/customXml/itemProps1.xml'));
  const rels = textOf(out, 'word/_rels/document.xml.rels');
  assert.ok(rels.includes('../customXml/item2.xml') && !rels.includes('../customXml/item1.xml'));
  assert.ok(!readZip(out).entries.some((e) => new TextDecoder().decode(e.read()).includes(OWNER)), 'the other part goes');
});

test('the warning lists the sources part among those that stay', () => {
  const w = readOfficeMetadata(docx()).warnings.find((x) => x.type === 'custom-xml');
  assert.deepEqual(w.bound, ['customXml/item2.xml']);
  assert.deepEqual(w.sources, ['customXml/item2.xml']);
  assert.match(w.message, /\(1 of 2 stay\)/);
});

test('an embedded document keeps its sources part too', () => {
  const outer = docx([['word/embeddings/Inner.docx', docx()]]);
  const out = writeOfficeMetadata(outer, {}, { removeAll: true });
  const inner = readZip(out).entries.find((e) => e.name === 'word/embeddings/Inner.docx').read();
  assert.deepEqual(customOf(inner), ['customXml/_rels/item2.xml.rels', 'customXml/item2.xml', 'customXml/itemProps2.xml']);
});

test('the note says the part holds the sources of the citations', async () => {
  const doc = await openFile('paper.docx', docx());
  const note = doc.hidden.find((n) => n.type === 'custom-xml');
  assert.match(note.text, /“Remove everything” leaves out 1 of them; metaset keeps the other, because it holds the sources of the citations in the document\./);
  assert.ok(!/content controls/i.test(note.text));
  const after = doc.reread(await doc.write({ removeAll: true, info: {} }));
  const kept = after.hidden.find((n) => n.type === 'custom-xml');
  assert.match(kept.text, /It holds the sources of the citations in the document, so metaset keeps it as it is, also when you remove everything\./);
});
