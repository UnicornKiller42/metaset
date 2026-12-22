// Custom properties in a part with another name, such as docProps/props.xml,
// are found through the package relationship. When no relationship names a
// custom properties part, the reader falls back to docProps/custom.xml. A
// package that also holds a leftover docProps/custom.xml showed only the
// renamed part; removing the custom properties dropped that part and its
// relationship, so the copy then showed the leftover's properties, which
// the page never had. The leftover now goes with them.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const VT = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const CT = 'application/vnd.openxmlformats-officedocument.custom-properties+xml';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties';
const custom = (name, value) => `<?xml version="1.0"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="${VT}"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="${name}"><vt:lpwstr>${value}</vt:lpwstr></property></Properties>`;
const docx = (targets) => writeZip([
  { name: '[Content_Types].xml', data: `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/docProps/props.xml" ContentType="${CT}"/><Override PartName="/docProps/custom.xml" ContentType="${CT}"/></Types>`, method: 8 },
  { name: '_rels/.rels', data: `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>${targets.map((t, i) => `<Relationship Id="rId${i + 4}" Type="${REL}" Target="${t}"/>`).join('')}</Relationships>`, method: 8 },
  { name: 'word/document.xml', data: '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>', method: 8 },
  { name: 'docProps/props.xml', data: custom('Client', 'Shown Client'), method: 8 },
  { name: 'docProps/custom.xml', data: custom('Matter', 'Leftover Matter'), method: 8 },
]);
const text = (bytes) => readZip(bytes).entries.map((e) => `${e.name}\n${new TextDecoder().decode(e.read())}`).join('\n');

for (const [label, targets] of [['a renamed part', ['docProps/props.xml']], ['two relationships', ['docProps/props.xml', 'docProps/custom.xml']]]) {
  test(`${label}: removing the custom properties leaves none for the copy to show`, () => {
    const src = docx(targets);
    assert.deepEqual(readOfficeMetadata(src).custom, { Client: 'Shown Client' });
    for (const out of [
      writeOfficeMetadata(src, {}, { removeAll: true }),
      writeOfficeMetadata(src, { custom: { Client: null } }),
    ]) {
      const m = readOfficeMetadata(out);
      assert.deepEqual(m.custom, {});
      assert.equal(m.hasCustom, false);
      const all = text(out);
      assert.ok(!all.includes('Leftover Matter') && !all.includes('Shown Client'));
      // No content type or relationship is left for a part that is gone.
      assert.ok(!all.includes('docProps/custom.xml') && !all.includes('docProps/props.xml'));
      assert.ok(!all.includes(REL));
    }
  });
}

test('a new custom property with Remove everything still goes to docProps/custom.xml', () => {
  const out = writeOfficeMetadata(docx(['docProps/props.xml']), { custom: { Fresh: 'new value' } }, { removeAll: true });
  assert.deepEqual(readOfficeMetadata(out).custom, { Fresh: 'new value' });
  const z = readZip(out);
  assert.deepEqual(z.entries.map((e) => e.name).filter((n) => n.startsWith('docProps/')), ['docProps/custom.xml']);
  const all = text(out);
  assert.ok(!all.includes('Leftover Matter') && !all.includes('docProps/props.xml'));
  assert.equal((all.match(/PartName="\/docProps\/custom\.xml"/g) ?? []).length, 1);
  assert.equal((all.match(new RegExp(`Type="${REL}"`, 'g')) ?? []).length, 1);
});

// docProps/app.xml: the page shows each plain field by its name whatever
// namespace it is in, so Remove everything takes out every such copy of
// Company, Manager and the rest, not only the ones in Office's namespace.
const app = (body) => writeZip([
  { name: '[Content_Types].xml', data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>', method: 8 },
  { name: '_rels/.rels', data: '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>', method: 8 },
  { name: 'word/document.xml', data: '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>', method: 8 },
  { name: 'docProps/app.xml', data: `<?xml version="1.0"?>${body}`, method: 8 },
]);

test('Remove everything takes out app.xml fields outside Office\'s namespace too', () => {
  for (const body of [
    '<Properties><Company>Plain Co</Company><Manager>Plain Boss</Manager><Pages>3</Pages></Properties>',
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Pages>3</Pages><x:Company xmlns:x="urn:example:other">Plain Co</x:Company><HyperlinkBase>https://plain.example/</HyperlinkBase></Properties>',
  ]) {
    const src = app(body);
    assert.ok(readOfficeMetadata(src).app.Company);
    const out = writeOfficeMetadata(src, {}, { removeAll: true });
    const m = readOfficeMetadata(out);
    for (const k of ['Company', 'Manager', 'HyperlinkBase', 'Template']) assert.equal(m.app[k], undefined, k);
    assert.equal(m.app.Pages, '3');
    const all = text(out);
    assert.ok(!all.includes('Plain Co') && !all.includes('Plain Boss') && !all.includes('plain.example'));
  }
});

// Without a leftover docProps/custom.xml to rewrite, the new part has to be
// added: the relationship and content type alone named a part that was not
// in the copy, and the new property was lost.
test('a new custom property with Remove everything is written when only a renamed part was there', () => {
  const src = readZip(docx(['docProps/props.xml']));
  const bytes = writeZip(src.entries.filter((e) => e.name !== 'docProps/custom.xml').map((e) => {
    const data = new TextDecoder().decode(e.read());
    return { name: e.name, data: e.name === '[Content_Types].xml' ? data.replace('<Override PartName="/docProps/custom.xml" ContentType="' + CT + '"/>', '') : data, method: 8 };
  }));
  assert.ok(!readZip(bytes).entries.some((e) => e.name === 'docProps/custom.xml'));
  const out = writeOfficeMetadata(bytes, { custom: { Fresh: 'new value' } }, { removeAll: true });
  assert.deepEqual(readOfficeMetadata(out).custom, { Fresh: 'new value' });
  const z = readZip(out);
  assert.deepEqual(z.entries.map((e) => e.name).filter((n) => n.startsWith('docProps/')), ['docProps/custom.xml']);
  const all = text(out);
  assert.ok(!all.includes('docProps/props.xml') && !all.includes('Shown Client'));
  assert.equal((all.match(/PartName="\/docProps\/custom\.xml"/g) ?? []).length, 1);
});
