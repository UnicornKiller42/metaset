// Office for Mac 2011 (and files it saved that later versions kept) writes
// links in the classic Mac form, with colons: the template a document was
// made from as "Macintosh HD:Users:jane.doe:...:Normal.dotm", a linked
// workbook as "Macintosh HD:Users:jane.doe:Desktop:budget.xlsx", sometimes
// as file:///Macintosh%20HD:... These name the author's account and folders
// like any other local path. metaset reports them with the other local links,
// and "remove everything" shortens them to the file name.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"`;
const TEMPLATE = 'Macintosh HD:Users:jane.doe:Library:Application Support:Microsoft:Office:User Templates:Normal.dotm';
const BUDGET = 'Macintosh HD:Users:jane.doe:Desktop:Budget 2019.xlsx';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;');
const rels = (list) => `${XML}<Relationships xmlns="${PR}">${list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${esc(target)}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
const settingsRels = (target) => rels([['rId1', 'attachedTemplate', target, true]]);

const CT_WORD = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>';

// A letter made from a template, as Word 2011 for Mac saves it.
const docx = (sRels) => zip([
  ['[Content_Types].xml', CT_WORD],
  ['_rels/.rels', rels([['rId1', 'officeDocument', 'word/document.xml']])],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Dear friend</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', rels([['rId1', 'settings', 'settings.xml']])],
  ['word/settings.xml', `${XML}<w:settings ${W}><w:zoom w:percent="100"/><w:attachedTemplate r:id="rId1"/></w:settings>`],
  ['word/_rels/settings.xml.rels', sRels],
]);

const CT_XL = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
  + '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>';
const S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

// A workbook with a formula that reads another workbook on the Mac it was made on.
const xlsx = (target) => zip([
  ['[Content_Types].xml', CT_XL],
  ['_rels/.rels', rels([['rId1', 'officeDocument', 'xl/workbook.xml']])],
  ['xl/workbook.xml', `${XML}<workbook ${S} xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rId2"/></externalReferences></workbook>`],
  ['xl/_rels/workbook.xml.rels', rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'externalLink', 'externalLinks/externalLink1.xml']])],
  ['xl/worksheets/sheet1.xml', `${XML}<worksheet ${S}><sheetData><row r="1"><c r="A1"><f>[1]Sheet1!A1</f><v>3</v></c></row></sheetData></worksheet>`],
  ['xl/externalLinks/externalLink1.xml', `${XML}<externalLink ${S} xmlns:r="${R}"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>`],
  ['xl/externalLinks/_rels/externalLink1.xml.rels', rels([['rId1', 'externalLinkPath', target, true]])],
]);

describe('classic Mac paths in links', () => {
  test('the template of a Word 2011 for Mac document is reported', () => {
    const links = byType(readOfficeMetadata(docx(settingsRels(TEMPLATE))).warnings)['local-file-links'];
    assert.ok(links, 'a Macintosh HD:Users:... template is a local link');
    assert.equal(links.count, 1);
    assert.deepEqual(links.targets, [TEMPLATE]);
    assert.deepEqual(links.parts, ['word/_rels/settings.xml.rels']);
  });

  test('remove everything shortens it to the file name', () => {
    const out = writeOfficeMetadata(docx(settingsRels(TEMPLATE)), {}, { removeAll: true });
    assert.equal(text(out, 'word/_rels/settings.xml.rels'), settingsRels('Normal.dotm'));
    for (const v of ['jane.doe', 'Macintosh HD', 'User Templates']) assert.ok(!allText(out).includes(v), v);
    assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined);
  });

  test('as a file: URL it shows as the Mac path and shortens to the file name, not to "."', () => {
    const url = 'file:///Macintosh%20HD:Users:jane.doe:Desktop:Cover%20Letter.dotx';
    const input = docx(settingsRels(url));
    assert.deepEqual(byType(readOfficeMetadata(input).warnings)['local-file-links'].targets, ['Macintosh HD:Users:jane.doe:Desktop:Cover Letter.dotx']);
    const out = writeOfficeMetadata(input, {}, { removeAll: true });
    assert.equal(text(out, 'word/_rels/settings.xml.rels'), settingsRels('Cover%20Letter.dotx'));
  });

  test('file://localhost/ shows as a plain path', () => {
    const links = byType(readOfficeMetadata(docx(settingsRels('file://localhost/Users/jane.doe/Templates/Letter.dotx'))).warnings)['local-file-links'];
    assert.deepEqual(links.targets, ['/Users/jane.doe/Templates/Letter.dotx']);
  });

  test('a linked workbook on a Mac, on a disk with any name', () => {
    for (const [target, short] of [
      [BUDGET, 'Budget 2019.xlsx'],
      ['Data:Users:jane.doe:Budget.xlsx', 'Budget.xlsx'],
      ['Projects Disk:Clients:Acme:Budget.xlsx', 'Budget.xlsx'],
    ]) {
      const input = xlsx(target);
      const links = byType(readOfficeMetadata(input).warnings)['local-file-links'];
      assert.ok(links, target);
      assert.deepEqual(links.targets, [target]);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(text(out, 'xl/externalLinks/_rels/externalLink1.xml.rels'), rels([['rId1', 'externalLinkPath', short, true]]), target);
    }
  });

  test('web links, mail links and plain file names are not Mac paths', () => {
    for (const target of ['Normal.dotm', 'mailto:jane.doe@example.com', 'https://example.com/a:b:c', 'urn:Users:x', 'Templates/Letter.dotx']) {
      const input = docx(settingsRels(target));
      assert.equal(byType(readOfficeMetadata(input).warnings)['local-file-links'], undefined, target);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(text(out, 'word/_rels/settings.xml.rels'), settingsRels(target), target);
    }
  });

  test('a plain save keeps the link as it is', () => {
    const input = docx(settingsRels(TEMPLATE));
    const out = writeOfficeMetadata(input, { core: { title: 'Letter' } }, {});
    assert.equal(text(out, 'word/_rels/settings.xml.rels'), settingsRels(TEMPLATE));
  });

  test('the note in the app, and what the save removed', async () => {
    const doc = await openFile('letter.docx', docx(settingsRels(TEMPLATE)));
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.ok(note);
    assert.ok(note.text.includes(TEMPLATE), note.text);
    const after = await openFile('letter.docx', writeOfficeMetadata(docx(settingsRels(TEMPLATE)), {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['links to files on this computer']);
  });
});
