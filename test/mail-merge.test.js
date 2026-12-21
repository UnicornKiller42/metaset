// A Word mail merge remembers its data source twice: as an external
// relationship in word/_rels/settings.xml.rels, and as plain text in
// word/settings.xml (the connection string, the ODSO copy of it and the
// SQL query). Both name the folder the address list was in, and so the
// author's account. metaset reports the paths in settings.xml with the
// other local links, and "remove everything" shortens them to the file name.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const LIST = 'C:\\Users\\jane.doe\\Documents\\Mailing\\Contacts 2026.xlsx';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');

const CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>';
const PKG_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
const DOC_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`;

// What Word for Windows writes for a letter merged from an Excel list.
const connect = (path) => `Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=${path};Mode=Read;Extended Properties="HDR=YES;IMEX=1;";Jet OLEDB:System database="";Jet OLEDB:Registry Path="";Jet OLEDB:Engine Type=37;Jet OLEDB:Database Locking Mode=0`;
const excelMerge = (path) => '<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/><w:dataType w:val="native"/>'
  + `<w:connectString w:val="${esc(connect(path))}"/><w:query w:val="SELECT * FROM \`Sheet1$\` "/><w:dataSource r:id="rId1"/><w:viewMergedData/>`
  + `<w:odso><w:udl w:val="${esc(connect(path))}"/><w:table w:val="Sheet1$"/><w:src r:id="rId2"/><w:colDelim w:val="9"/><w:type w:val="database"/><w:fHdr/></w:odso></w:mailMerge>`;
// A Word table as the list: the path is in the query.
const wordMerge = (path) => '<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/><w:dataType w:val="textFile"/>'
  + `<w:connectString w:val=""/><w:query w:val="SELECT * FROM ${esc(path)}"/><w:dataSource r:id="rId1"/></w:mailMerge>`;
const settings = (merge) => `${XML}<w:settings ${W}><w:zoom w:percent="100"/>${merge}<w:defaultTabStop w:val="708"/></w:settings>`;
const sourceRels = (path, n) => `${XML}<Relationships xmlns="${PR}">`
  + Array.from({ length: n }, (_, i) => `<Relationship Id="rId${i + 1}" Type="${R}/mailMergeSource" Target="file:///${esc(path.replace(/ /g, '%20'))}" TargetMode="External"/>`).join('')
  + '</Relationships>';

const docx = (merge, rels) => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Dear friend</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', DOC_RELS],
  ['word/settings.xml', settings(merge)],
  ...(rels ? [['word/_rels/settings.xml.rels', rels]] : []),
]);
const excelLetter = () => docx(excelMerge(LIST), sourceRels(LIST, 2));

describe('mail merge data source', () => {
  test('readOfficeMetadata reports the paths in settings.xml with the other local links', () => {
    const links = byType(readOfficeMetadata(excelLetter()).warnings)['local-file-links'];
    assert.ok(links);
    assert.equal(links.count, 4, 'two relationships, the connection string and its ODSO copy');
    assert.deepEqual(links.targets, [LIST]);
    assert.deepEqual(links.parts, ['word/settings.xml', 'word/_rels/settings.xml.rels']);
  });

  test('a path only in settings.xml is reported too', () => {
    const path = '/Users/jane.doe/Documents/Recipients.docx';
    const links = byType(readOfficeMetadata(docx(wordMerge(path), null)).warnings)['local-file-links'];
    assert.ok(links);
    assert.equal(links.count, 1);
    assert.deepEqual(links.targets, [path]);
    assert.deepEqual(links.parts, ['word/settings.xml']);
  });

  test('remove everything shortens them to the file name and keeps the rest of the merge', () => {
    const input = excelLetter();
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    for (const v of ['jane.doe', 'Mailing', 'Users']) assert.ok(!allText(out).includes(v), v);
    assert.equal(text(out, 'word/settings.xml'), settings(excelMerge('Contacts 2026.xlsx')), 'only the paths change');
    assert.match(text(out, 'word/_rels/settings.xml.rels'), /Target="Contacts%202026\.xlsx" TargetMode="External"/);
    assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined);
    const again = writeOfficeMetadata(out, {}, { removeAll: true });
    assert.equal(text(again, 'word/settings.xml'), text(out, 'word/settings.xml'), 'a second save has nothing left to do');
  });

  test('a Word list in the query, on Windows, a network share and a Mac', () => {
    for (const [path, short] of [
      ['C:\\Users\\jane.doe\\Documents\\Recipients.docx', 'Recipients.docx'],
      ['\\\\fileserver\\home\\jdoe\\Recipients.docx', 'Recipients.docx'],
      ['/Users/jane.doe/Documents/Recipients.docx', 'Recipients.docx'],
    ]) {
      const out = writeOfficeMetadata(docx(wordMerge(path), sourceRels(path, 1)), {}, { removeAll: true });
      assert.equal(text(out, 'word/settings.xml'), settings(wordMerge(short)), path);
      assert.ok(!allText(out).includes('Documents'), path);
    }
  });

  test('a plain save keeps the merge as it is; other settings are not touched', () => {
    const input = excelLetter();
    const out = writeOfficeMetadata(input, { core: { title: 'Letter' } }, {});
    assert.equal(text(out, 'word/settings.xml'), text(input, 'word/settings.xml'));
    // (Paths in document variables count too since patch 68: see doc-variables.test.js.)
    const plain = docx('<w:attachedTemplate r:id="rId1"/><w:attachedSchema w:val="Data Source=C:\\Users\\x\\a.xlsx"/>', null);
    assert.equal(byType(readOfficeMetadata(plain).warnings)['local-file-links'], undefined, 'only the mail merge values and document variables count');
  });

  test('the note in the app, and what the save removed', async () => {
    const doc = await openFile('letter.docx', excelLetter());
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.match(note.text, /^4 links in this document point to files on the computer it was made on, such as C:\\Users\\jane\.doe\\Documents\\Mailing\\Contacts 2026\.xlsx/);
    const after = await openFile('letter.docx', writeOfficeMetadata(excelLetter(), {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['links to files on this computer']);
  });
});
