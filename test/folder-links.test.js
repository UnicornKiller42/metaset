// A link to a folder rather than a file: file:///C:/Users/jdoe/ or
// C:\Users\jdoe\ with a separator at the end, or a home folder alone
// (/home/jdoe, C:\Users\jdoe). "Remove everything" shortens a local link to
// its last part, the file name, and for such a link that last part is the
// user's name. A link that ends in a separator, and one whose last part sits
// right under a home root (Users, home or Documents and Settings) with
// nothing above it but a drive or file:, now shortens to "." (the folder
// the file is in), the placeholder shortTarget already gives a link it
// cannot keep a name of. "." is a valid relative link in every format, and
// a valid name and name tree key in a PDF; an empty string is not valid for
// some of them (an Office relationship's Target, a PDF attachment's name).
// A link whose last part is a file keeps its name as before, and the note
// still shows the whole path before cleaning.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { shortTarget } from '../src/local-paths.js';
import { svgMetadata, stripSvg } from '../src/image-meta.js';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { makePdf, pages, stream, assertAbsent } from './helpers.js';

describe('shortTarget and folders', () => {
  test('a path that ends in a separator is a folder and shortens to "."', () => {
    assert.equal(shortTarget('file:///C:/Users/jdoe/'), '.');
    assert.equal(shortTarget('C:\\Users\\jdoe\\'), '.');
    assert.equal(shortTarget('C:\\Users\\jdoe\\Reports\\'), '.');
    assert.equal(shortTarget('/Users/qmarlowe/'), '.');
    assert.equal(shortTarget('\\\\fileserver\\jdoe\\'), '.');
    assert.equal(shortTarget('file:///C:%5CUsers%5Cjdoe%5C'), '.');
    assert.equal(shortTarget('C:\\Users\\jdoe\\#top'), '.#top');
    assert.equal(shortTarget('Macintosh HD:Users:jdoe:'), '.');
  });

  // The rule for a path with no separator at the end: its last part is a
  // home folder when the part before it is Users, home or Documents and
  // Settings and nothing comes before that but a drive, file: or localhost.
  // By syntax such a part could be a file, but a file right in the home
  // root is rare and a user name there is the common case.
  test('a home folder alone shortens to "."', () => {
    assert.equal(shortTarget('C:\\Users\\jdoe'), '.');
    assert.equal(shortTarget('C:/Users/jdoe'), '.');
    assert.equal(shortTarget('/home/jdoe'), '.');
    assert.equal(shortTarget('/Users/janesvg'), '.');
    assert.equal(shortTarget('file:///C:/Users/jdoe'), '.');
    assert.equal(shortTarget('file://localhost/home/jdoe'), '.');
    assert.equal(shortTarget('file:///C%3A%5CUsers%5Cjdoe'), '.');
    assert.equal(shortTarget('C:\\Documents and Settings\\jdoe'), '.');
    assert.equal(shortTarget('Macintosh HD:Users:jdoe'), '.');
  });

  test('a file keeps its name, also deeper under a home root or on another root', () => {
    assert.equal(shortTarget('C:\\Users\\jdoe\\Reports\\q3.xlsx'), 'q3.xlsx');
    assert.equal(shortTarget('/home/jdoe/notes.txt'), 'notes.txt');
    assert.equal(shortTarget('file:///C:/Users/jdoe/Budget.xlsx#Sheet1'), 'Budget.xlsx#Sheet1');
    assert.equal(shortTarget('D:\\Clients\\Budget.xlsx'), 'Budget.xlsx');
    assert.equal(shortTarget('\\\\fileserver\\clients\\jdoe'), 'jdoe');
    assert.equal(shortTarget('Macintosh HD:Users:jdoe:Desktop:list.xlsx'), 'list.xlsx');
  });
});

describe('folder links in an SVG', () => {
  const NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"';
  const svg = (a, b) => `<svg ${NS}><a xlink:href="${a}"><rect width="1" height="1"/></a><a href="${b}"><rect width="1" height="1"/></a></svg>`;
  const L = (s) => new Uint8Array(Buffer.from(s, 'latin1'));

  test('"Remove everything" leaves no user name', () => {
    const input = L(svg('file:///C:/Users/jdoe/', '/home/jdoe'));
    assert.deepEqual(svgMetadata(input), ['local links']);
    const out = Buffer.from(stripSvg(input)).toString('latin1');
    assert.equal(out, svg('.', '.'));
    assert.deepEqual(svgMetadata(L(out)), []);
  });
});

describe('folder links in a PDF', () => {
  const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'local-file-links');

  function linkedPdf() {
    const ps = pages(['Links']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R 11 0 R]')] : [n, b]));
    return makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        ...ps,
        [10, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (file:///C:/Users/jdoe/) >> >>'],
        [11, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /F (/home/jdoe) >> >>'],
      ],
      trailer: '/Root 1 0 R',
    }]);
  }

  test('the note shows the whole path, and "Remove everything" leaves "."', () => {
    const w = find(linkedPdf());
    assert.deepEqual(w.targets, ['/home/jdoe', 'C:/Users/jdoe/']);
    const out = writeMetadata(linkedPdf(), { removeAll: true });
    assertAbsent(out, ['jdoe']);
    const text = Buffer.from(out).toString('latin1');
    assert.match(text, /\/URI \(\.\)/);
    assert.match(text, /\/F \(\.\)/);
    assert.equal(find(out), undefined);
  });

  // Two attached files named by a folder, and one already named ".": their
  // keys in the name tree stay apart, numbered as any two equal names are.
  function attachedPdf() {
    return makePdf([{
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(.) 24 0 R (C:\\\\Users\\\\jdoe\\\\) 20 0 R (C:\\\\Users\\\\jdoe\\\\Old\\\\) 22 0 R] >> >> >>'],
        ...pages(['Files']),
        [20, '<< /Type /Filespec /F (C:\\\\Users\\\\jdoe\\\\) /UF (C:\\\\Users\\\\jdoe\\\\) /Desc (/home/jdoe) /EF << /F 21 0 R >> >>'],
        [21, stream('/Type /EmbeddedFile', 'x')],
        [22, '<< /Type /Filespec /F (C:\\\\Users\\\\jdoe\\\\Old\\\\) /EF << /F 21 0 R >> >>'],
        [24, '<< /Type /Filespec /F (.) /EF << /F 21 0 R >> >>'],
      ],
      trailer: '/Root 1 0 R',
    }]);
  }

  test('attached files named by a folder get "." and numbered keys', () => {
    const w = find(attachedPdf());
    assert.equal(w.attachmentNames, 2);
    assert.equal(w.descriptions, 1);
    assert.ok(w.targets.includes('C:\\Users\\jdoe\\'));
    const out = writeMetadata(attachedPdf(), { removeAll: true });
    assertAbsent(out, ['jdoe', 'Old']);
    const text = Buffer.from(out).toString('latin1');
    // Keys in order, each with the object it names: ".", then the two
    // folders in the tree's order. Objects are renumbered on writing.
    const keys = /\/EmbeddedFiles <<\s*\/Names \[\(\.\) (\d+) 0 R \(\. \\\(2\\\)\) (\d+) 0 R \(\. \\\(3\\\)\) (\d+) 0 R\]/.exec(text);
    assert.ok(keys, 'keys ".", ". (2)" and ". (3)"');
    const obj = (n) => new RegExp(`\\n${n} 0 obj\\n([^\\n]*)`).exec(text)[1];
    assert.match(obj(keys[1]), /^<<\/Type \/Filespec \/F \(\.\) \/EF/);
    assert.match(obj(keys[2]), /\/F \(\.\) \/UF \(\.\) \/Desc \(\.\)/);
    assert.match(obj(keys[3]), /^<<\/Type \/Filespec \/F \(\.\) \/EF/);
    assert.equal(find(out), undefined);
  });
});

describe('folder links in a Word document', () => {
  const T = { time: 0x6000, date: 0x5a21 };
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"`;
  const rels = (list) => `${XML}<Relationships xmlns="${PR}">${list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
  const docx = () => writeZip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', rels([['rId1', `${R}/officeDocument`, 'word/document.xml']])],
    ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:hyperlink r:id="rId1"><w:r><w:t>Home</w:t></w:r></w:hyperlink><w:hyperlink r:id="rId2"><w:r><w:t>Report</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`],
    ['word/_rels/document.xml.rels', rels([['rId1', `${R}/hyperlink`, 'file:///C:\\Users\\jdoe\\', true], ['rId2', `${R}/hyperlink`, 'file:///C:\\Users\\jdoe\\Reports\\q3.xlsx', true]])],
  ].map(([name, data]) => ({ name, data, method: 8, ...T })));
  const links = (bytes) => readOfficeMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

  test('the note shows the folder; "Remove everything" leaves "." for it and the file name for the file', () => {
    assert.deepEqual(links(docx()).targets.sort(), ['C:\\Users\\jdoe\\', 'C:\\Users\\jdoe\\Reports\\q3.xlsx']);
    const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
    const relsText = new TextDecoder().decode(readZip(out).entries.find((e) => e.name === 'word/_rels/document.xml.rels').read());
    assert.match(relsText, /Id="rId1" Type="[^"]*" Target="\." TargetMode="External"/);
    assert.match(relsText, /Id="rId2" Type="[^"]*" Target="q3\.xlsx" TargetMode="External"/);
    assert.ok(!readZip(out).entries.some((e) => new TextDecoder().decode(e.read()).includes('jdoe')));
    assert.equal(links(out), undefined);
  });
});

// A home folder written in another form: PDF's own path syntax names the
// drive with no colon (/C/Users/...), a Mac keeps the home folders of
// another disk under /Volumes, and a relative link may climb to the home
// root first (../Users/...). Each is a home folder alone as much as
// C:\Users\jdoe is. A share on a server is in unc-home-folders.test.js.
describe('home folders under a PDF drive, a Mac volume or a relative climb', () => {
  test('each shortens to "."', () => {
    assert.equal(shortTarget('/C/Users/janesvg', false), '.');
    assert.equal(shortTarget('/c/Documents and Settings/jdoe', false), '.');
    assert.equal(shortTarget('/Volumes/Macintosh HD/Users/janesvg'), '.');
    assert.equal(shortTarget('file:///Volumes/Macintosh%20HD/Users/janesvg'), '.');
    assert.equal(shortTarget('/Volumes/Backup/home/jdoe'), '.');
    assert.equal(shortTarget('../Users/janesvg'), '.');
    assert.equal(shortTarget('..\\..\\Users\\jdoe'), '.');
  });

  test('a file or a deeper folder there keeps its name', () => {
    assert.equal(shortTarget('/C/Users/qmarlowe/Desktop/q3.pdf', false), 'q3.pdf');
    assert.equal(shortTarget('/Volumes/Macintosh HD/Users/qmarlowe/Desktop'), 'Desktop');
    assert.equal(shortTarget('../Users/qmarlowe/Reports'), 'Reports');
    assert.equal(shortTarget('/Volumes/Backup/Clients/jdoe'), 'jdoe');
    assert.equal(shortTarget('/data/projects/Users/janesvg'), 'janesvg');
    assert.equal(shortTarget('\\\\fileserver\\team\\home\\jdoe'), 'jdoe');
  });

  const linked = () => makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R /OpenAction 10 0 R >>'],
      ...pages(['Links']),
      [10, '<< /S /GoToR /F (/C/Users/janesvg) /D [0 /Fit] >>'],
    ],
    trailer: '/Root 1 0 R',
  }]);

  test('a PDF GoToR to a home folder in PDF form: the note shows it, "Remove everything" leaves "."', () => {
    const w = readMetadata(linked()).warnings.find((x) => x.type === 'local-file-links');
    assert.ok(w.targets.some((t) => t.includes('janesvg')), JSON.stringify(w.targets));
    const out = writeMetadata(linked(), { removeAll: true });
    assertAbsent(out, ['janesvg']);
    assert.match(Buffer.from(out).toString('latin1'), /\/F \(\.\)/);
    const again = writeMetadata(out, { removeAll: true });
    assert.match(Buffer.from(again).toString('latin1'), /\/F \(\.\)/);
  });
});

// A Windows home folder as WSL (/mnt/c/Users/...) or Cygwin
// (/cygdrive/c/Users/...) mounts the drive, or with steps in place or up
// right after the drive (C:/../Users/...): the user's name was kept, as the
// drive came in a form isTop did not know. Each is a home folder alone as
// much as C:\Users\jdoe is. A file there keeps its name, and a folder under
// /mnt that is not a drive letter is no drive.
describe('home folders under a WSL or Cygwin drive, or after dot steps', () => {
  test('each shortens to "."', () => {
    assert.equal(shortTarget('/mnt/c/Users/janesvg'), '.');
    assert.equal(shortTarget('/mnt/d/home/jdoe'), '.');
    assert.equal(shortTarget('file:///mnt/c/Users/janesvg'), '.');
    assert.equal(shortTarget('/cygdrive/c/Users/janesvg'), '.');
    assert.equal(shortTarget('/cygdrive/c/Documents and Settings/jdoe', false), '.');
    assert.equal(shortTarget('C:/../Users/janesvg'), '.');
    assert.equal(shortTarget('C:/./Users/janesvg'), '.');
    assert.equal(shortTarget('C:\\..\\Users\\jdoe'), '.');
    assert.equal(shortTarget('file:///C:/./../Users/janesvg#top'), '.#top');
  });

  test('a file or a folder that is not a home folder keeps its name', () => {
    assert.equal(shortTarget('/mnt/c/Users/janesvg/report.docx'), 'report.docx');
    assert.equal(shortTarget('/cygdrive/c/Users/qmarlowe/Desktop'), 'Desktop');
    assert.equal(shortTarget('C:/../Users/qmarlowe/q3.xlsx'), 'q3.xlsx');
    assert.equal(shortTarget('/mnt/data/home2/x'), 'x');
    assert.equal(shortTarget('/mnt/backup/x'), 'x');
    assert.equal(shortTarget('/mnt/data/home/jdoe'), 'jdoe');
    assert.equal(shortTarget('/mnt/Users/janesvg'), 'janesvg');
    assert.equal(shortTarget('C:\\Data\\..\\Users\\jdoe'), 'jdoe');
  });
});
