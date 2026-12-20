// Excel and PowerPoint on Windows keep each sheet's print setup in
// xl/printerSettings/*.bin (ppt/printerSettings/*.bin), a Windows DEVMODE
// that starts with the printer's name, often a network name such as
// \\PRINT01\Finance-3rd-floor, and can end with the driver's private data,
// where some drivers keep the user name. metaset reports the printer and,
// unless keepPrinter is set, leaves the name and the private data out; the
// rest of the setup (paper, orientation, copies) and the part's references stay.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PRINTER = '\\\\PRINT01\\Finance-3rd-floor';
const USER = 'jdoe-contoso';

const utf16 = (s) => Buffer.from(s, 'utf16le');
// A DEVMODEW as Windows writes it: 220 public bytes, then the driver's data.
function devmode(name, priv = utf16(`JobOwner=${USER}\0`)) {
  const d = Buffer.alloc(220 + priv.length);
  utf16(name).copy(d, 0);
  d.writeUInt16LE(0x0401, 64); // dmSpecVersion
  d.writeUInt16LE(0x0600, 66); // dmDriverVersion
  d.writeUInt16LE(220, 68); // dmSize
  d.writeUInt16LE(priv.length, 70); // dmDriverExtra
  d.writeUInt32LE(0x0001_0303, 72); // dmFields
  d.writeUInt16LE(2, 76); // dmOrientation: landscape
  d.writeUInt16LE(9, 78); // dmPaperSize: A4
  d.writeUInt16LE(3, 88); // dmCopies
  utf16('A4').copy(d, 102); // dmFormName
  priv.copy(d, 220);
  return d;
}

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? data : new Uint8Array(data), method: 8, ...T })));
const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((e) => e.name === name).read());
const allBytes = (bytes) => Buffer.concat(readZip(bytes).entries.map((e) => Buffer.from(e.read())));
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const has = (bytes, s) => allBytes(bytes).includes(utf16(s)) || allBytes(bytes).includes(Buffer.from(s, 'latin1'));

const SHEET = `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheetData/>`
  + '<pageSetup paperSize="9" orientation="landscape" copies="3" r:id="rId1"/></worksheet>';

const xlsx = (bin) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`],
  ['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`],
  ['xl/worksheets/sheet1.xml', SHEET],
  ['xl/worksheets/_rels/sheet1.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>`],
  ['xl/printerSettings/printerSettings1.bin', bin],
]);

// A Word document with that workbook embedded (the data behind a chart).
const docx = (inner) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/word/document.xml" ContentType="application/xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document/>`],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', inner],
]);

const BIN = 'xl/printerSettings/printerSettings1.bin';

describe('the printer in the print setup (printerSettings*.bin)', () => {
  test('is reported, with the printer name', () => {
    const w = byType(readOfficeMetadata(xlsx(devmode(PRINTER))).warnings).printer;
    assert.ok(w, 'a printer warning');
    assert.deepEqual(w.printers, [PRINTER]);
    assert.deepEqual(w.parts, [BIN]);
    assert.equal(w.dropped, true);
  });

  test('a plain save drops the name and the driver data and keeps the rest of the setup', () => {
    const input = xlsx(devmode(PRINTER));
    const out = writeOfficeMetadata(input, { core: { creator: 'Erika Muster' } });
    assert.ok(!has(out, 'PRINT01'), 'the printer name is gone from every part');
    assert.ok(!has(out, USER), 'the user name in the driver data is gone');
    const before = devmode(PRINTER);
    const after = part(out, BIN);
    assert.equal(after.length, 220);
    assert.ok(after.subarray(0, 64).every((b) => b === 0), 'the name is blank');
    assert.equal(after.readUInt16LE(68), 220);
    assert.equal(after.readUInt16LE(70), 0, 'no driver data');
    assert.deepEqual(after.subarray(64, 68), before.subarray(64, 68));
    assert.deepEqual(after.subarray(72, 220), before.subarray(72, 220), 'paper, orientation, copies and form stay');
    // Every reference to the part stays.
    assert.equal(part(out, 'xl/worksheets/sheet1.xml').toString(), SHEET);
    assert.deepEqual(part(out, 'xl/worksheets/_rels/sheet1.xml.rels'), part(input, 'xl/worksheets/_rels/sheet1.xml.rels'));
    assert.equal(byType(readOfficeMetadata(out).warnings).printer, undefined);
  });

  test('"Remove everything" drops it too, and PowerPoint parts the same', () => {
    const out = writeOfficeMetadata(xlsx(devmode(PRINTER)), {}, { removeAll: true });
    assert.ok(!has(out, 'PRINT01'));
    const pptx = zip([
      ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`],
      ['ppt/presentation.xml', `${XML}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`],
      ['ppt/printerSettings/printerSettings1.bin', devmode('Brother Laser Erika')],
    ]);
    assert.deepEqual(byType(readOfficeMetadata(pptx).warnings).printer.printers, ['Brother Laser Erika']);
    assert.ok(!has(writeOfficeMetadata(pptx, {}), 'Brother Laser Erika'));
  });

  test('a setup with no name and no driver data, or bytes that are not a DEVMODE, are copied byte for byte', () => {
    const raw = (b) => {
      const e = readZip(b).entries.find((x) => x.name === BIN);
      return b.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
    };
    for (const bin of [devmode('', Buffer.alloc(0)), Buffer.from('not a devmode, a Mac print setup maybe'), Buffer.alloc(300, 0xff)]) {
      const input = xlsx(bin);
      assert.equal(byType(readOfficeMetadata(input).warnings).printer, undefined);
      assert.deepEqual(raw(writeOfficeMetadata(input, { core: { creator: 'Erika Muster' } })), raw(input));
    }
  });

  test('keepPrinter copies the part as it is', () => {
    const out = writeOfficeMetadata(xlsx(devmode(PRINTER)), {}, { keepPrinter: true });
    assert.deepEqual(part(out, BIN), devmode(PRINTER));
  });

  test('a workbook embedded in a Word document loses it too', () => {
    const input = docx(xlsx(devmode(PRINTER)));
    assert.ok(byType(readOfficeMetadata(input).warnings)['embedded-documents'], 'the embedded workbook is reported');
    const out = writeOfficeMetadata(input, {});
    const inner = part(out, 'word/embeddings/Microsoft_Excel_Worksheet.xlsx');
    assert.ok(!has(inner, 'PRINT01'));
    assert.ok(!has(inner, USER));
  });

  test('the note in the app, and the line after saving', async () => {
    const doc = await openFile('budget.xlsx', xlsx(devmode(PRINTER)));
    const note = doc.hidden.find((n) => n.type === 'printer');
    assert.ok(note, 'a note');
    assert.equal(note.text, `The print setup names the printer it was last set up for, ${PRINTER}, which can name a company, an office or a computer, and the printer driver can add its own data, sometimes with a user name. metaset leaves both out of the new copy; paper size and the rest of the print setup stay.`);
    assert.equal(note.dropped, true);
    assert.doesNotMatch(note.text, /safe/i);
    const after = await openFile('budget.xlsx', writeOfficeMetadata(xlsx(devmode(PRINTER)), {}));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['name of the printer']);
  });
});
