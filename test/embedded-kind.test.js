// A package's kind comes from its main part's content type. An Office file
// embedded as an object is listed by its own content type too ("Word
// Macro-Enabled Document" in a workbook is ms-word.document.macroEnabled.12),
// and must not make a workbook or a deck look like a Word document: Word's
// title copy in app.xml would then be the first sheet's or font's name.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

const rels = (main) => `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
  + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${main}"/>`
  + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
  + '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>';
const types = (main, mainType, embedded) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + embedded.map(([ext, type]) => `<Default Extension="${ext}" ContentType="${type}"/>`).join('')
  + `<Override PartName="/${main}" ContentType="${mainType}"/>`
  + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
  + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>';
const app = (application, heading, part) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + `<Application>${application}</Application><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>${heading}</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>`
  + `<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>${part}</vt:lpstr></vt:vector></TitlesOfParts><Company>Marlowe Freight</Company></Properties>`;
const core = `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Shipping plan</dc:title><dc:creator>Quinn Marlowe</dc:creator></cp:coreProperties>`;

const DOCM = ['docm', 'application/vnd.ms-word.document.macroEnabled.12'];
const XLSM = ['xlsm', 'application/vnd.ms-excel.sheet.macroEnabled.12'];

const workbook = (embedded) => zip([
  ['[Content_Types].xml', types('xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', embedded)],
  ['_rels/.rels', rels('xl/workbook.xml')],
  ['docProps/app.xml', app('Microsoft Excel', 'Worksheets', 'Routes 2027')],
  ['docProps/core.xml', core],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Routes 2027" sheetId="1"/></sheets></workbook>`],
]);
const deck = (embedded) => zip([
  ['[Content_Types].xml', types('ppt/presentation.xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', embedded)],
  ['_rels/.rels', rels('ppt/presentation.xml')],
  ['docProps/app.xml', app('Microsoft Office PowerPoint', 'Fonts Used', 'Calibri')],
  ['docProps/core.xml', core],
  ['ppt/presentation.xml', `${XML}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`],
]);

test('a workbook with an embedded macro-enabled Word document is still a workbook', () => {
  const x = workbook([DOCM]);
  const m = readOfficeMetadata(x);
  assert.equal(m.kind, 'xlsx');
  assert.deepEqual(m.titleCopies, []);
  // The sheet's name in app.xml stays: on a normal save and with removeAll.
  assert.match(text(writeOfficeMetadata(x, { core: { creator: 'Someone Else' } }), 'docProps/app.xml'), /<vt:lpstr>Routes 2027<\/vt:lpstr><\/vt:vector><\/TitlesOfParts>/);
  const clean = writeOfficeMetadata(x, {}, { removeAll: true });
  assert.match(text(clean, 'docProps/app.xml'), /<vt:lpstr>Routes 2027<\/vt:lpstr>/);
  assert.doesNotMatch(text(clean, 'docProps/app.xml'), /Marlowe Freight/);
});

test('a deck with an embedded macro-enabled document or workbook is still a deck', () => {
  for (const embedded of [[DOCM], [XLSM], [DOCM, XLSM]]) {
    const x = deck(embedded);
    assert.equal(readOfficeMetadata(x).kind, 'pptx', embedded.map(([ext]) => ext).join('+'));
    assert.deepEqual(readOfficeMetadata(x).titleCopies, []);
    assert.match(text(writeOfficeMetadata(x, {}, { removeAll: true }), 'docProps/app.xml'), /<vt:lpstr>Calibri<\/vt:lpstr>/);
  }
});

test('macro-enabled packages and templates are still told by their main part', () => {
  const kinds = [
    ['application/vnd.ms-word.document.macroEnabled.main+xml', 'docx'],
    ['application/vnd.ms-word.template.macroEnabledTemplate.main+xml', 'docx'],
    ['application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml', 'docx'],
    ['application/vnd.ms-excel.sheet.macroEnabled.main+xml', 'xlsx'],
    ['application/vnd.ms-excel.template.macroEnabled.main+xml', 'xlsx'],
    ['application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml', 'pptx'],
    ['application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml', 'pptx'],
  ];
  for (const [type, kind] of kinds) {
    // A neutral main part name, so only the content type can tell.
    const x = zip([
      ['[Content_Types].xml', types('main.xml', type, [DOCM])],
      ['_rels/.rels', rels('main.xml')],
      ['docProps/core.xml', core],
      ['main.xml', `${XML}<x/>`],
    ]);
    assert.equal(readOfficeMetadata(x).kind, kind, type);
  }
});
