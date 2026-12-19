// Word keeps a copy of the document title in docProps/app.xml, under the
// heading pair "Title": <TitlesOfParts><vt:vector><vt:lpstr>The title</...>.
// A new title (or none) must reach that copy too, or the old title stays in
// the file and the read-back check finds it.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { checkGone } from '../src/verify.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OLD = 'Bewerbung Firma Alt';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

const MAIN = {
  docx: ['word/document.xml', 'wordprocessingml.document.main+xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>'],
  pptx: ['ppt/presentation.xml', 'presentationml.presentation.main+xml', '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'],
};

// The app.xml Word writes: one heading pair, "Title" (or "Titel" in German
// Word), and the title itself in TitlesOfParts.
const wordApp = (heading = 'Title', title = OLD) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + '<Template>Normal.dotm</Template><TotalTime>3</TotalTime><Pages>1</Pages><Words>2</Words><Application>Microsoft Office Word</Application><DocSecurity>0</DocSecurity>'
  + `<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>${heading}</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>`
  + `<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>${title}</vt:lpstr></vt:vector></TitlesOfParts>`
  + '<Company></Company><AppVersion>14.0000</AppVersion></Properties>';

const core = (title = OLD) => `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">`
  + `<dc:title>${title}</dc:title><dc:creator>Erika Muster</dc:creator></cp:coreProperties>`;

function pkg(kind = 'docx', app = wordApp(), coreXml = core()) {
  const [main, ct, body] = MAIN[kind];
  return zip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + `<Override PartName="/${main}" ContentType="application/vnd.openxmlformats-officedocument.${ct}"/>`
      + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
      + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'],
    ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/>`
      + `<Relationship Id="rId2" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>`
      + `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/></Relationships>`],
    [main, `${XML}${body}`],
    ['docProps/core.xml', coreXml],
    ['docProps/app.xml', app],
  ]);
}

const titles = (bytes) => [...text(bytes, 'docProps/app.xml').matchAll(/<TitlesOfParts>(.*?)<\/TitlesOfParts>/g)].map((m) => m[1]);

describe("Word's copy of the title in app.xml", () => {
  test('a new title replaces the copy; the old title is nowhere in the file', () => {
    const out = writeOfficeMetadata(pkg(), { core: { title: 'Bewerbung Neu' } });
    assert.deepEqual(titles(out), ['<vt:vector size="1" baseType="lpstr"><vt:lpstr>Bewerbung Neu</vt:lpstr></vt:vector>']);
    assert.equal(readOfficeMetadata(out).core.title, 'Bewerbung Neu');
    assert.deepEqual(checkGone(out, [OLD])[0].found, []);
    // The rest of app.xml is kept.
    const app = text(out, 'docProps/app.xml');
    assert.match(app, /<vt:lpstr>Title<\/vt:lpstr>/);
    assert.match(app, /<Application>Microsoft Office Word<\/Application>/);
    assert.match(app, /<Template>Normal\.dotm<\/Template>/);
  });

  test('whatever language the heading is in', () => {
    const out = writeOfficeMetadata(pkg('docx', wordApp('Titel')), { core: { title: 'Neu' } });
    assert.match(titles(out)[0], /<vt:lpstr>Neu<\/vt:lpstr>/);
    assert.deepEqual(checkGone(out, [OLD])[0].found, []);
  });

  test('a removed title empties the copy, as Word leaves it without a title', () => {
    const out = writeOfficeMetadata(pkg(), { core: { title: null } });
    assert.deepEqual(titles(out), ['<vt:vector size="1" baseType="lpstr"><vt:lpstr/></vt:vector>']);
    assert.equal(readOfficeMetadata(out).core.title, null);
    assert.deepEqual(checkGone(out, [OLD])[0].found, []);
  });

  test('"Remove everything" empties it too', () => {
    const out = writeOfficeMetadata(pkg(), {}, { removeAll: true });
    assert.deepEqual(checkGone(out, [OLD])[0].found, []);
  });

  test('a save that keeps the title leaves app.xml byte for byte', () => {
    const input = pkg();
    for (const changes of [{ core: { creator: 'Jane Doe' } }, { core: { title: OLD } }]) {
      const out = writeOfficeMetadata(input, changes);
      assert.equal(text(out, 'docProps/app.xml'), wordApp());
    }
  });

  test('an entry that is not the title stays', () => {
    // A second heading pair, as in a document whose headings Word lists too.
    const app = wordApp('Title', OLD)
      .replace('<vt:vector size="2" baseType="variant">', '<vt:vector size="4" baseType="variant">')
      .replace('</vt:vector></HeadingPairs>', '<vt:variant><vt:lpstr>Headings</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>')
      .replace('<vt:vector size="1" baseType="lpstr">', '<vt:vector size="2" baseType="lpstr">')
      .replace('</vt:vector></TitlesOfParts>', '<vt:lpstr>Something else</vt:lpstr></vt:vector></TitlesOfParts>');
    const out = writeOfficeMetadata(pkg('docx', app), { core: { title: 'Neu' } });
    assert.deepEqual(titles(out), ['<vt:vector size="2" baseType="lpstr"><vt:lpstr>Neu</vt:lpstr><vt:lpstr>Something else</vt:lpstr></vt:vector>']);
  });

  test('PowerPoint slide titles are content, not a copy: they stay', () => {
    const app = wordApp('Slide Titles').replace('Microsoft Office Word', 'Microsoft Office PowerPoint');
    const out = writeOfficeMetadata(pkg('pptx', app), { core: { title: 'Neu' } });
    assert.equal(text(out, 'docProps/app.xml'), app);
  });
});
