// Custom XML parts (customXml/item1.xml with its itemProps1.xml and
// _rels), where SharePoint and other add-ins keep their own data, often
// names. "Remove everything" leaves them out, with their content types and
// the relationships that point at them, except a part that Word content
// controls are bound to (w:dataBinding): the document shows its data, so it
// stays and the note says why. Other saves keep every part as it is.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const ID1 = '{5A1B2C3D-0000-4000-8000-000000000001}';
const ID2 = '{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}';
const CORE_ID = '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}';
const OWNER = 'Fenna Holloway';
const ABSTRACT = 'Quarterly numbers for Wexley';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const props = (id) => `${XML}<ds:datastoreItem ds:itemID="${id}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`;
const itemRels = (n) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/customXmlProps" Target="itemProps${n}.xml"/></Relationships>`;
const ITEM1 = `${XML}<p:properties xmlns:p="http://schemas.microsoft.com/office/2006/metadata/properties"><documentManagement><Owner><UserInfo><DisplayName>${OWNER}</DisplayName></UserInfo></Owner></documentManagement></p:properties>`;
const ITEM2 = `${XML}<CoverPageProperties xmlns="http://schemas.microsoft.com/office/2006/coverPageProps"><Abstract>${ABSTRACT}</Abstract></CoverPageProperties>`;

// body: what word/document.xml holds inside <w:body>.
const docx = (body = '<w:p/>', extra = []) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>'
    + '<Override PartName="/customXml/itemProps2.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body>${body}</w:body></w:document>`],
  ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/customXml" Target="../customXml/item1.xml"/><Relationship Id="rId2" Type="${R}/customXml" Target="../customXml/item2.xml"/><Relationship Id="rId3" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
  ['word/styles.xml', `${XML}<w:styles ${W}/>`],
  ['customXml/item1.xml', ITEM1],
  ['customXml/itemProps1.xml', props(ID1)],
  ['customXml/_rels/item1.xml.rels', itemRels(1)],
  ['customXml/item2.xml', ITEM2],
  ['customXml/itemProps2.xml', props(ID2)],
  ['customXml/_rels/item2.xml.rels', itemRels(2)],
  ...extra,
]);
// A content control showing the cover page abstract from item2.
const bound = (attrs = ` w:storeItemID="${ID2}"`) => `<w:sdt><w:sdtPr><w:dataBinding w:prefixMappings="xmlns:ns0='http://schemas.microsoft.com/office/2006/coverPageProps'" w:xpath="/ns0:CoverPageProperties[1]/ns0:Abstract[1]"${attrs}/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>${ABSTRACT}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;

const names = (bytes) => readZip(bytes).entries.map((e) => e.name);
const textOf = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return e ? new TextDecoder().decode(e.read()) : null;
};
const customOf = (bytes) => names(bytes).filter((n) => /^customXml\//.test(n)).sort();
const warning = (bytes) => readOfficeMetadata(bytes).warnings.find((w) => w.type === 'custom-xml');

describe('Remove everything', () => {
  test('leaves every custom XML part out when nothing is bound to it', () => {
    const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
    assert.deepEqual(customOf(out), []);
    const ct = textOf(out, '[Content_Types].xml');
    assert.ok(!ct.includes('itemProps'), 'no content type for a missing part');
    assert.ok(ct.includes('/word/document.xml'));
    const rels = textOf(out, 'word/_rels/document.xml.rels');
    assert.ok(!rels.includes('customXml'), 'no relationship points at a missing part');
    assert.ok(rels.includes('Target="styles.xml"'), 'the other relationships stay');
    assert.equal(warning(out), undefined);
  });

  test('keeps a part that content controls are bound to, with its properties and relationship', () => {
    const out = writeOfficeMetadata(docx(bound()), {}, { removeAll: true });
    assert.deepEqual(customOf(out), ['customXml/_rels/item2.xml.rels', 'customXml/item2.xml', 'customXml/itemProps2.xml']);
    assert.equal(textOf(out, 'customXml/item2.xml'), ITEM2);
    assert.ok(textOf(out, '[Content_Types].xml').includes('/customXml/itemProps2.xml'));
    assert.ok(!textOf(out, '[Content_Types].xml').includes('/customXml/itemProps1.xml'));
    const rels = textOf(out, 'word/_rels/document.xml.rels');
    assert.ok(rels.includes('../customXml/item2.xml') && !rels.includes('../customXml/item1.xml'));
    assert.ok(!names(out).some((n) => textOf(out, n)?.includes(OWNER)), 'the unbound part is gone');
    const w = warning(out);
    assert.deepEqual(w.parts, ['customXml/item2.xml']);
    assert.deepEqual(w.bound, ['customXml/item2.xml']);
  });

  test('a binding that names no part: every part stays', () => {
    const out = writeOfficeMetadata(docx(bound('')), {}, { removeAll: true });
    assert.equal(customOf(out).length, 6);
    assert.deepEqual(warning(docx(bound(''))).bound, ['customXml/item1.xml', 'customXml/item2.xml']);
  });

  test('a binding to the document properties keeps no custom XML part', () => {
    const out = writeOfficeMetadata(docx(bound(` w:storeItemID="${CORE_ID}"`)), {}, { removeAll: true });
    assert.deepEqual(customOf(out), []);
  });

  test('custom XML parts of an embedded document go too', () => {
    const outer = docx('<w:p/>', [['word/embeddings/Inner.docx', docx()]]);
    const out = writeOfficeMetadata(outer, {}, { removeAll: true });
    const inner = readZip(out).entries.find((e) => e.name === 'word/embeddings/Inner.docx').read();
    assert.deepEqual(customOf(inner), []);
    assert.ok(textOf(inner, 'word/_rels/document.xml.rels').includes('Target="styles.xml"'));
  });
});

describe('other saves', () => {
  test('keep every custom XML part as it is, also in an embedded document', () => {
    const outer = docx('<w:p/>', [['word/embeddings/Inner.docx', docx('<w:p/>', [['docProps/core.xml', `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Gus Inkerman</dc:creator></cp:coreProperties>`]])]]);
    const out = writeOfficeMetadata(outer, { core: { title: 'Plan' } });
    assert.equal(customOf(out).length, 6);
    assert.equal(textOf(out, 'customXml/item1.xml'), ITEM1);
    assert.ok(textOf(out, 'word/_rels/document.xml.rels').includes('../customXml/item1.xml'));
    const inner = readZip(out).entries.find((e) => e.name === 'word/embeddings/Inner.docx').read();
    assert.equal(readOfficeMetadata(inner).core.creator, null, 'the embedded document was cleaned');
    assert.equal(customOf(inner).length, 6, 'the embedded document keeps them');
  });
});

describe('the notes', () => {
  test('nothing bound: Remove everything leaves them out', async () => {
    const doc = await openFile('report.docx', docx());
    const note = doc.hidden.find((n) => n.type === 'custom-xml');
    assert.match(note.text, /2 custom XML parts/);
    assert.match(note.text, /“Remove everything” leaves them out; other saves keep them as they are\./);
    assert.ok(!/\bsafe/i.test(note.text));
    const after = doc.reread(await doc.write({ removeAll: true, info: {} }));
    assert.equal(after.hidden.some((n) => n.type === 'custom-xml'), false);
    assert.ok(hiddenGone(doc.hidden, after.hidden).includes('custom XML parts'));
  });

  test('one bound: the note says which stays and why', async () => {
    const doc = await openFile('report.docx', docx(bound()));
    const note = doc.hidden.find((n) => n.type === 'custom-xml');
    assert.match(note.text, /“Remove everything” leaves out 1 of them; metaset keeps the other, because content controls in the document show its data\./);
    const after = doc.reread(await doc.write({ removeAll: true, info: {} }));
    const kept = after.hidden.find((n) => n.type === 'custom-xml');
    assert.match(kept.text, /a custom XML part/);
    assert.match(kept.text, /Content controls in the document show its data, so metaset keeps it as it is, also when you remove everything\./);
  });
});

describe('custom XML parts inside an embedded document', () => {
  const outer = (inner) => docx('<w:p/>', [['word/embeddings/Inner.docx', inner]]).slice();
  // The outer file without custom XML parts of its own.
  const strip = (bytes) => writeZip(readZip(bytes).entries.filter((e) => !/^customXml\//.test(e.name)).map((e) => ({ name: e.name, data: e.read(), method: 8, ...T })));

  test('are counted, said to go with Remove everything, and listed as gone after it', async () => {
    const bytes = strip(outer(docx()));
    const w = readOfficeMetadata(bytes).warnings.find((x) => x.type === 'embedded-custom-xml');
    assert.equal(w.count, 2);
    assert.deepEqual(w.parts, ['word/embeddings/Inner.docx > customXml/item1.xml', 'word/embeddings/Inner.docx > customXml/item2.xml']);
    const doc = await openFile('outer.docx', bytes);
    const note = doc.hidden.find((n) => n.type === 'embedded-custom-xml');
    assert.match(note.text, /^A document embedded in this one has 2 custom XML parts, which add-ins such as SharePoint use to store their own data, and they can hold names or other details\. “Remove everything” leaves them out; other saves keep them as they are\.$/);
    assert.ok(!/\bsafe/i.test(note.text));
    const kept = doc.reread(await doc.write({ info: { title: 'Plan' } }));
    assert.ok(kept.hidden.some((n) => n.type === 'embedded-custom-xml'), 'another save keeps them');
    const after = doc.reread(await doc.write({ removeAll: true, info: {} }));
    assert.equal(after.hidden.some((n) => n.type === 'embedded-custom-xml'), false);
    assert.ok(hiddenGone(doc.hidden, after.hidden).includes('custom XML parts of embedded documents'));
  });

  test('a bound one is said to stay', async () => {
    const bytes = strip(outer(docx(bound())));
    const doc = await openFile('outer.docx', bytes);
    const note = doc.hidden.find((n) => n.type === 'embedded-custom-xml');
    assert.match(note.text, /“Remove everything” leaves out 1 of them; metaset keeps the other, because content controls in the embedded document show its data\./);
    const after = doc.reread(await doc.write({ removeAll: true, info: {} }));
    assert.match(after.hidden.find((n) => n.type === 'embedded-custom-xml').text, /has a custom XML part.*Content controls in the embedded document show its data, so metaset keeps it as it is, also when you remove everything\./);
  });
});

test('custom XML parts two levels down are reported and go with Remove everything', () => {
  const strip = (bytes) => writeZip(readZip(bytes).entries.filter((e) => !/^customXml\//.test(e.name)).map((e) => ({ name: e.name, data: e.read(), method: 8, ...T })));
  const mid = strip(docx('<w:p/>', [['word/embeddings/Deeper.docx', docx()]]));
  const bytes = strip(docx('<w:p/>', [['word/embeddings/Mid.docx', mid]]));
  const w = readOfficeMetadata(bytes).warnings.find((x) => x.type === 'embedded-custom-xml');
  assert.equal(w.count, 2);
  assert.deepEqual(w.docs, ['word/embeddings/Mid.docx > word/embeddings/Deeper.docx']);
  const out = writeOfficeMetadata(bytes, {}, { removeAll: true });
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'embedded-custom-xml'), undefined);
});

test('the report message counts one part in an embedded document as one', () => {
  const strip = (bytes) => writeZip(readZip(bytes).entries.filter((e) => !/^customXml\//.test(e.name)).map((e) => ({ name: e.name, data: e.read(), method: 8, ...T })));
  const bytes = strip(docx('<w:p/>', [['word/embeddings/Inner.docx', docx(bound())]]));
  const message = (b) => readOfficeMetadata(b).warnings.find((x) => x.type === 'embedded-custom-xml').message;
  assert.match(message(bytes), /^2 customXml parts in embedded documents .*\(1 stays\)\.$/);
  const out = writeOfficeMetadata(bytes, {}, { removeAll: true });
  assert.match(message(out), /^1 customXml part in an embedded document \(SharePoint and other add-ins\) can hold more properties; .*\(it stays\)\.$/);
});
