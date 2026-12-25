// Excel and PowerPoint add-ins (.xlam, .ppam) are ordinary OOXML packages,
// a workbook or presentation whose main part has the add-in content type
// (ms-excel.addin.macroEnabled.main+xml, ms-powerpoint.addin.macroEnabled
// .main+xml). The reader already knew those types, but the page refused the
// files by their ending, so their author, company and dates could not be
// removed. They open now, keep their ending and their content type, and the
// note on their macros shows as for a .xlsm.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { openFile, saveName } from '../src/ui-formats.js';
import { readZip, writeZip } from '../src/zip.js';

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CORE = `${DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Jane Doe</dc:creator><cp:lastModifiedBy>Jane Doe</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-03-01T09:00:00Z</dcterms:created></cp:coreProperties>`;

const ADDINS = {
  xlam: {
    main: 'xl/workbook.xml',
    type: 'application/vnd.ms-excel.addin.macroEnabled.main+xml',
    body: `${DECL}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets/></workbook>`,
    vba: 'xl/vbaProject.bin',
    kind: 'xlsx',
  },
  ppam: {
    main: 'ppt/presentation.xml',
    type: 'application/vnd.ms-powerpoint.addin.macroEnabled.main+xml',
    body: `${DECL}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`,
    vba: 'ppt/vbaProject.bin',
    kind: 'pptx',
  },
};

const addin = ({ main, type, body, vba }) => writeZip([
  { name: '[Content_Types].xml', data: `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/${main}" ContentType="${type}"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>` },
  { name: '_rels/.rels', data: `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="${main}"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>` },
  { name: main, data: body },
  { name: `${main.replace(/[^/]+$/, '')}_rels/${main.replace(/^.*\//, '')}.rels`, data: `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>` },
  { name: vba, data: new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3, 4]) },
  { name: 'docProps/core.xml', data: CORE },
]);

const part = (bytes, name) => readZip(bytes).entries.find((e) => e.name === name).read();
const text = (bytes, name) => new TextDecoder().decode(part(bytes, name));

for (const [ext, a] of Object.entries(ADDINS)) {
  describe(`an add-in (.${ext})`, () => {
    test('opens as its kind, with its author and a note on its macros', async () => {
      const doc = await openFile(`Tools.${ext}`, addin(a));
      assert.equal(doc.kind, a.kind);
      assert.equal(doc.values.creator, 'Jane Doe');
      assert.ok(doc.hidden.some((n) => n.type === 'macros'), JSON.stringify(doc.hidden.map((n) => n.type)));
    });

    test('also with its ending in capitals, as Office ships them', async () => {
      assert.equal((await openFile(`TOOLS.${ext.toUpperCase()}`, addin(a))).kind, a.kind);
    });

    test('the clean copy keeps its ending, content type and macros', async () => {
      const src = addin(a);
      const doc = await openFile(`Tools.${ext}`, src);
      const out = doc.write({ info: { creator: null, lastModifiedBy: null }, removeAll: true });
      assert.equal(saveName(`Tools.${ext}`, doc.kind), `Tools.${ext}`);
      assert.equal(saveName(`Tools.${ext}`, 'pdf'), 'Tools.pdf');
      assert.ok(text(out, '[Content_Types].xml').includes(a.type));
      assert.deepEqual(part(out, a.vba), part(src, a.vba));
      assert.equal(doc.reread(out).values.creator ?? '', '');
    });
  });
}

describe('the README names the add-ins', () => {
  test('step 1 lists .xlam and .ppam among the files dropping takes', () => {
    const readme = readFileSync(new URL('../README.md', import.meta.url), 'utf8');
    assert.match(readme, /dropping also takes macro-enabled files, templates, add-ins, PowerPoint shows/);
    assert.match(readme, /\.xlam, \.ppam/);
  });
});
