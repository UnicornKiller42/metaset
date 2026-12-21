// PowerPoint 2013 and later keep the account of a classic comment's author
// inside its entry in ppt/commentAuthors.xml: <p15:presenceInfo
// userId="jane@contoso.com" providerId="AD"/> in the cmAuthor's extLst.
// Renaming comment authors puts the new name there too, as it does for the
// modern authors in ppt/authors.xml, so the old account goes with the old name.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip, readZip } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const P15 = 'http://schemas.microsoft.com/office/powerpoint/2012/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function deck() {
  return writeZip([
    ['[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
      + '<Override PartName="/ppt/commentAuthors.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"/></Types>'],
    ['_rels/.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`],
    ['ppt/presentation.xml', `${DECL}<p:presentation xmlns:p="${P}"/>`],
    ['ppt/_rels/presentation.xml.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${REL}/commentAuthors" Target="commentAuthors.xml"/></Relationships>`],
    ['ppt/commentAuthors.xml', `${DECL}<p:cmAuthorLst xmlns:p="${P}"><p:cmAuthor id="1" name="Priya Presenter" initials="PP" lastIdx="1" clrIdx="0">`
      + `<p:extLst><p:ext uri="{19B8F6BF-5375-455C-9EA6-DF929625EA0E}"><p15:presenceInfo xmlns:p15="${P15}" userId="S::priya.presenter@contoso.example::4242" providerId="AD"/></p:ext></p:extLst>`
      + '</p:cmAuthor></p:cmAuthorLst>'],
  ].map(([name, data]) => ({ name, data })));
}

const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((e) => e.name === name).read()).toString('utf8');

test('a classic comment author with an account is reported by name', () => {
  const w = readOfficeMetadata(deck()).warnings.find((x) => x.type === 'comment-authors');
  assert.deepEqual(w.names, ['Priya Presenter']);
});

test('renaming comment authors replaces the account in presenceInfo too', () => {
  const out = writeOfficeMetadata(deck(), {}, { commentAuthors: 'Grace Newauthor' });
  const t = part(out, 'ppt/commentAuthors.xml');
  assert.match(t, /name="Grace Newauthor"/);
  assert.match(t, /<p15:presenceInfo [^>]*userId="Grace Newauthor"/);
  assert.match(t, /<p15:presenceInfo [^>]*providerId="None"/);
  assert.ok(!/priya/i.test(Buffer.from(out).toString('latin1')), 'no trace of the old account');
  assert.ok(!/priya/i.test(t));
});
