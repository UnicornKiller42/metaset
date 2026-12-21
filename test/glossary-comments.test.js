// A Word document's glossary (word/glossary/, the building blocks of a
// template or a cover page) is a document of its own and can have its own
// comments and list of people. Their names are reported and renamed as the
// main document's are.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const docx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/glossaryDocument" Target="glossary/document.xml"/></Relationships>`],
  ['word/glossary/document.xml', `${XML}<w:glossaryDocument ${W}><w:docParts><w:docPart><w:docPartBody><w:p><w:commentRangeStart w:id="0"/><w:r><w:t>block</w:t></w:r><w:commentRangeEnd w:id="0"/></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`],
  ['word/glossary/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/></Relationships>`],
  ['word/glossary/comments.xml', `${XML}<w:comments ${W}><w:comment w:id="0" w:author="Gwen Glossop" w:date="2021-01-01T00:00:00Z" w:initials="GG"><w:p><w:r><w:t>Reword this block</w:t></w:r></w:p></w:comment></w:comments>`],
  ['word/glossary/people.xml', `${XML}<w15:people ${W15}><w15:person w15:author="Gwen Glossop"><w15:presenceInfo w15:providerId="AD" w15:userId="S::gwen@glossop.example::42"/></w15:person></w15:people>`],
]);
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const warn = (bytes, type) => readOfficeMetadata(bytes).warnings.filter((w) => w.type === type);

test('comments and people in the glossary are reported', () => {
  const [comments] = warn(docx(), 'comment-authors');
  assert.ok(comments, 'a comment-authors note');
  assert.deepEqual(comments.names, ['Gwen Glossop']);
  assert.deepEqual(comments.parts, ['word/glossary/comments.xml']);
  const people = warn(docx(), 'people');
  assert.equal(people.length, 1);
  assert.deepEqual(people[0].names, ['Gwen Glossop']);
  assert.deepEqual(people[0].parts, ['word/glossary/people.xml']);
});

test('commentAuthors renames the glossary comments and their people entry', () => {
  const out = writeOfficeMetadata(docx(), {}, { commentAuthors: 'Pat Newname' });
  const comments = text(out, 'word/glossary/comments.xml');
  assert.match(comments, /w:author="Pat Newname"/);
  assert.match(comments, /w:initials="PN"/);
  assert.match(comments, /Reword this block/, 'what the comment says stays');
  const people = text(out, 'word/glossary/people.xml');
  assert.match(people, /<w15:person w15:author="Pat Newname"\/>/);
  for (const old of ['Gwen Glossop', 'gwen@glossop.example']) {
    assert.ok(!comments.includes(old) && !people.includes(old), `${old} gone`);
  }
});
