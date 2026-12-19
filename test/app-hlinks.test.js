// Word and PowerPoint keep a copy of every hyperlink in docProps/app.xml
// (HLinks: six variants per link, the address fifth). When "remove
// everything" shortens a link to a file on the author's computer, the copy
// must be shortened too, or the full path (with the account name) stays in
// the file.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"`;
const PATH = 'C:\\Users\\jdoe\\Documents\\Gehalt 2019.xlsx';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
const rels = (list) => `${XML}<Relationships xmlns="${PR}">${list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${type}" Target="${esc(target)}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;

// One link: hash, app, document type, info, address, place in it.
const hlink = (address, sub = '') => ['3473463', '0', '0', '5'].map((n) => `<vt:variant><vt:i4>${n}</vt:i4></vt:variant>`).join('')
  + `<vt:variant><vt:lpwstr>${address}</vt:lpwstr></vt:variant><vt:variant><vt:lpwstr>${sub}</vt:lpwstr></vt:variant>`;
const app = (links) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + '<Template>Normal.dotm</Template><TotalTime>4</TotalTime><Pages>1</Pages><Application>Microsoft Office Word</Application><DocSecurity>0</DocSecurity>'
  + `<Company>Muster GmbH</Company><LinksUpToDate>false</LinksUpToDate><CharactersWithSpaces>12</CharactersWithSpaces><SharedDoc>false</SharedDoc>`
  + `<HLinks><vt:vector size="${links.length * 6}" baseType="variant">${links.join('')}</vt:vector></HLinks>`
  + '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>';

// A letter with a link to a spreadsheet on the author's disk and one to a web page.
const docx = (appXml = app([hlink(PATH), hlink('https://example.com/', 'top')])) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'],
  ['_rels/.rels', rels([['rId1', `${R}/officeDocument`, 'word/document.xml'], ['rId2', `${R}/extended-properties`, 'docProps/app.xml']])],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:hyperlink r:id="rId1"><w:r><w:t>Zahlen</w:t></w:r></w:hyperlink><w:hyperlink r:id="rId2"><w:r><w:t>Web</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', rels([['rId1', `${R}/hyperlink`, `file:///${PATH}`, true], ['rId2', `${R}/hyperlink`, 'https://example.com/#top', true]])],
  ['docProps/app.xml', appXml],
]);

describe('the copies of links in app.xml (HLinks)', () => {
  test('a local link and its copy in app.xml count as one link, both parts named', () => {
    const links = byType(readOfficeMetadata(docx()).warnings)['local-file-links'];
    assert.equal(links.count, 1);
    assert.deepEqual(links.targets, [PATH]);
    assert.deepEqual(links.parts.sort(), ['docProps/app.xml', 'word/_rels/document.xml.rels']);
  });

  test('a copy alone (the link itself already gone) is still reported', () => {
    const only = zip(readZip(docx()).entries.map((e) => [e.name, e.name === 'word/_rels/document.xml.rels' ? rels([]) : e.read()]));
    const links = byType(readOfficeMetadata(only).warnings)['local-file-links'];
    assert.equal(links.count, 1);
    assert.deepEqual(links.parts, ['docProps/app.xml']);
  });

  test('remove everything shortens the copy with the link; the path is nowhere in the file', () => {
    const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
    const appText = text(out, 'docProps/app.xml');
    assert.match(appText, /<vt:lpwstr>Gehalt 2019\.xlsx<\/vt:lpwstr>/);
    // The web link and the rest of the vector stay.
    assert.match(appText, /<vt:lpwstr>https:\/\/example\.com\/<\/vt:lpwstr><\/vt:variant><vt:variant><vt:lpwstr>top<\/vt:lpwstr>/);
    assert.match(appText, /<vt:vector size="12" baseType="variant">/);
    assert.equal((appText.match(/<vt:i4>3473463<\/vt:i4>/g) ?? []).length, 2);
    assert.ok(!appText.includes('Muster GmbH'), 'removeAll still clears the company');
    for (const v of ['jdoe', 'C:\\Users', 'Documents']) assert.ok(!allText(out).includes(v), v);
    assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined);
  });

  test('shortenLocalLinks alone changes only the path in app.xml', () => {
    const input = docx();
    const out = writeOfficeMetadata(input, {}, { shortenLocalLinks: true });
    assert.equal(text(out, 'docProps/app.xml'), text(input, 'docProps/app.xml').replace(PATH, 'Gehalt 2019.xlsx'));
  });

  test('without shortening the copy stays as it is', () => {
    const input = docx();
    const out = writeOfficeMetadata(input, { core: { creator: 'A' } });
    assert.equal(text(out, 'docProps/app.xml'), text(input, 'docProps/app.xml'));
  });

  test('escaped characters and file: URLs in the copy', () => {
    const url = 'file:///C:/Users/jdoe/Desktop/Q&amp;A.docx';
    const out = writeOfficeMetadata(docx(app([hlink(url)])), {}, { shortenLocalLinks: true });
    assert.match(text(out, 'docProps/app.xml'), /<vt:lpwstr>Q&amp;A\.docx<\/vt:lpwstr>/);
    assert.ok(!allText(out).includes('jdoe'));
  });
});
