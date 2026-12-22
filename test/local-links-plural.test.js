// The note on links to local files said "A link in this document points to
// files on the computer it was made on, such as D:/...", with one link and
// one file. It now says "points to a file" for one link, as the note on a
// single file description already says "names a file"; more links still
// "point to files". OpenDocument files, which get the note since the last
// release, show the same wording as Office files.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODT = 'application/vnd.oasis.opendocument.text';
const odt = (body) => writeZip([
  { name: 'mimetype', data: ODT, method: 0 },
  { name: 'content.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:text>${body}</office:text></office:body></office:document-content>` },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${ODT}"/>\n</manifest:manifest>` },
]);
const link = (href) => `<text:p><text:a xlink:type="simple" xlink:href="${href}">x</text:a></text:p>`;
const picture = (href) => `<draw:frame><draw:image xlink:href="${href}" xlink:type="simple"/></draw:frame>`;
const noteOf = async (body) => (await openFile('letter.odt', odt(body))).hidden.find((n) => n.type === 'local-file-links')?.text;

test('one link points to a file', async () => {
  const text = await noteOf(link('file:///D:/Projekte/jdoe/Budget.ods'));
  assert.equal(text, 'A link in this document points to a file on the computer it was made on, such as D:/Projekte/jdoe/Budget.ods, which can show a user name and folder names. “Remove everything” shortens it to the file name.');
});

test('one link and a picture', async () => {
  const text = await noteOf(link('/home/jdoe/notes.odt') + picture('/home/jdoe/Pictures/logo.png'));
  assert.match(text, /^A link in this document points to a file and a picture keeps the path of the file it was inserted from on the computer it was made on, /);
  assert.match(text, /“Remove everything” shortens them to the file name\.$/);
});

test('more links still point to files', async () => {
  const text = await noteOf(link('/home/jdoe/a.odt') + link('/home/jdoe/b.odt'));
  assert.match(text, /^2 links in this document point to files on the computer it was made on, such as /);
});

test('three links name the first two in sorted order, not the third', async () => {
  const text = await noteOf(link('/home/jdoe/c.odt') + link('/home/jdoe/a.odt') + link('/home/jdoe/b.odt'));
  assert.equal(text, '3 links in this document point to files on the computer it was made on, such as /home/jdoe/a.odt, /home/jdoe/b.odt, which can show a user name and folder names. “Remove everything” shortens them to the file name.');
});

// The report message readOdfMetadata (and readOfficeMetadata and
// readMetadata for a PDF) gives says the same: one link points to a file.
test('the report message: one link points to a file, more to files', async () => {
  const { readOdfMetadata } = await import('../src/odf.js');
  const message = (body) => readOdfMetadata(odt(body)).warnings.find((w) => w.type === 'local-file-links').message;
  assert.match(message(link('/home/jdoe/a.odt')), /^1 link points to a file on the computer this was made on \(/);
  assert.match(message(link('/home/jdoe/a.odt') + picture('/home/jdoe/Pictures/logo.png')), /^1 link points to a file and 1 picture keeps the path/);
  assert.match(message(link('/home/jdoe/a.odt') + link('/home/jdoe/b.odt')), /^2 links point to files on the computer/);
});
