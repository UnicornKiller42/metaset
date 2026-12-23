// A home folder reached over the network: Windows shares C:\Users as
// \\<computer>\Users, and the drive itself as the admin share \\<computer>\C$,
// so \\server\Users\jdoe and \\server\C$\Users\jdoe are a home folder alone
// as much as C:\Users\jdoe is, and their last part is the user's name.
// They now shorten to "." too, also as a file: URL with the server as host;
// a file or a deeper folder there keeps its name, and a share with another
// name (\\server\clients\jdoe) keeps its last part as before.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { shortTarget } from '../src/local-paths.js';
import { svgMetadata, stripSvg } from '../src/image-meta.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { makePdf, pages, assertAbsent } from './helpers.js';

describe('a home folder on a server\'s share', () => {
  test('each shortens to "."', () => {
    assert.equal(shortTarget('\\\\server\\Users\\jdoe'), '.');
    assert.equal(shortTarget('\\\\fileserver\\home\\jdoe'), '.');
    assert.equal(shortTarget('\\\\server\\C$\\Users\\jdoe'), '.');
    assert.equal(shortTarget('//server/home/jdoe'), '.');
    assert.equal(shortTarget('file://server/home/jdoe'), '.');
    assert.equal(shortTarget('file:///\\\\server\\Users\\jdoe'), '.');
    assert.equal(shortTarget('file:///%5C%5Cserver%5CUsers%5Cjdoe'), '.');
    assert.equal(shortTarget('\\\\server\\Users\\jdoe#top'), '.#top');
  });

  test('a file, a deeper folder or another share keeps its name', () => {
    assert.equal(shortTarget('\\\\server\\Users\\jdoe\\notes.txt'), 'notes.txt');
    assert.equal(shortTarget('\\\\server\\Users\\jdoe\\Desktop'), 'Desktop');
    assert.equal(shortTarget('\\\\server\\clients\\jdoe'), 'jdoe');
    assert.equal(shortTarget('\\\\server\\share\\Users\\jdoe'), 'jdoe');
    assert.equal(shortTarget('file://localhost/data/home/jdoe'), 'jdoe');
    assert.equal(shortTarget('file:///data/home/jdoe'), 'jdoe');
  });
});

describe('a home folder on a share in an SVG, a PDF and a Word document', () => {
  test('SVG: "Remove everything" leaves "."', () => {
    const svg = (a) => `<svg xmlns="http://www.w3.org/2000/svg"><a href="${a}"><rect width="1" height="1"/></a></svg>`;
    const input = new Uint8Array(Buffer.from(svg('\\\\server\\Users\\jdoe'), 'latin1'));
    assert.deepEqual(svgMetadata(input), ['local links']);
    assert.equal(Buffer.from(stripSvg(input)).toString('latin1'), svg('.'));
  });

  test('PDF: the note shows the share, "Remove everything" leaves "."', () => {
    const pdf = () => makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /OpenAction 10 0 R >>'],
        ...pages(['Links']),
        [10, '<< /S /Launch /F (\\\\\\\\server\\\\Users\\\\jdoe) >>'],
      ],
      trailer: '/Root 1 0 R',
    }]);
    const find = (bytes) => readMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
    assert.deepEqual(find(pdf()).targets, ['\\\\server\\Users\\jdoe']);
    const out = writeMetadata(pdf(), { removeAll: true });
    assertAbsent(out, ['jdoe']);
    assert.match(Buffer.from(out).toString('latin1'), /\/F \(\.\)/);
    assert.equal(find(out), undefined);
  });

  test('Word: a hyperlink to the share becomes "."', () => {
    const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const docx = () => writeZip([
      ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
        + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
      ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
      ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"><w:body><w:p><w:hyperlink r:id="rId1"><w:r><w:t>Home</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`],
      ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/hyperlink" Target="file:///\\\\server\\Users\\jdoe" TargetMode="External"/></Relationships>`],
    ].map(([name, data]) => ({ name, data, method: 8 })));
    const links = (bytes) => readOfficeMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
    assert.deepEqual(links(docx()).targets, ['\\\\server\\Users\\jdoe']);
    const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
    const rels = new TextDecoder().decode(readZip(out).entries.find((e) => e.name === 'word/_rels/document.xml.rels').read());
    assert.match(rels, /Target="\." TargetMode="External"/);
    assert.ok(!readZip(out).entries.some((e) => new TextDecoder().decode(e.read()).includes('jdoe')));
  });
});
