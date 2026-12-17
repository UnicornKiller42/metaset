// Writes the files behind the sample buttons, with no dependencies:
//   examples/jane-doe-cv.pdf             "Try a sample" (a tiny hand-written PDF writer)
//   examples/jane-doe-cover-letter.docx  "Try a Word sample" (hand-written XML, zipped by src/zip.js)
// Every name, address and date in them is made up.
//
//   node scripts/make-sample.mjs
//
// The story the file tells: a CV saved from Chrome as "J. Doe (draft)",
// then edited once more by a tool that appended an incremental update with
// the author "Jane Doe". The draft name is still inside the file, which is
// what metaset's read-back check should show is gone from the new copy.
// The output is the same bytes on every run.

import { writeFileSync, mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { writeZip } from '../src/zip.js';

const CHROME = 142;
export const SAMPLE = {
  title: 'Jane Doe – CV',
  author: 'Jane Doe',
  olderAuthor: 'J. Doe (draft)',
  creator: `Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/${CHROME}.0.0.0 Safari/537.36`,
  producer: `Skia/PDF m${CHROME}`,
  created: "D:20261103091512+00'00'",
  modified: "D:20261110174233+00'00'",
};

// A literal string, escaped.
const lit = (s) => `(${s.replace(/[\\()]/g, (c) => `\\${c}`)})`;
// A text string as UTF-16BE hex with a byte order mark (for the en dash).
const utf16 = (s) => `<FEFF${[...s].map((c) => c.charCodeAt(0).toString(16).padStart(4, '0').toUpperCase()).join('')}>`;

const LINES = [
  [28, 'Jane Doe'],
  [12, 'Product designer, Exampletown'],
  [10, 'jane.doe@example.com    +00 000 0000 000'],
  [0, ''],
  [14, 'Experience'],
  [10, '2023 to now    Senior product designer, Example Widgets Ltd.'],
  [10, '2019 to 2023   Designer, Sample & Co.'],
  [10, '2017 to 2019   Junior designer, Placeholder Studio'],
  [0, ''],
  [14, 'Education'],
  [10, '2017    B.A. Interaction Design, University of Exampletown'],
  [0, ''],
  [14, 'Skills'],
  [10, 'Research, prototyping, design systems, accessibility'],
];

function content() {
  let y = 740;
  let out = 'BT\n';
  for (const [size, text] of LINES) {
    y -= size ? size + 12 : 10;
    if (!text) continue;
    const font = size >= 14 ? 'F2' : 'F1';
    out += `/${font} ${size} Tf 1 0 0 1 72 ${y} Tm ${lit(text)} Tj\n`;
  }
  return `${out}ET`;
}

function info({ author, modified }) {
  return `<< /Title ${utf16(SAMPLE.title)} /Author ${lit(author)} /Creator ${lit(SAMPLE.creator)} /Producer ${lit(SAMPLE.producer)} /CreationDate ${lit(SAMPLE.created)} /ModDate ${lit(modified)} >>`;
}

// revisions: [{ objects: [[num, body]], trailer }]; later ones are
// incremental updates with /Prev.
function writePdf(revisions) {
  // Chrome's (Skia's) header and binary line.
  let out = '%PDF-1.4\n%\xd3\xeb\xe9\xe1\n';
  let prev = null;
  let size = 0;
  for (const [ri, rev] of revisions.entries()) {
    const offsets = [];
    for (const [num, body] of rev.objects) {
      offsets.push([num, out.length]);
      out += `${num} 0 obj\n${body}\nendobj\n`;
      size = Math.max(size, num + 1);
    }
    const xrefAt = out.length;
    out += 'xref\n';
    if (ri === 0) out += '0 1\n0000000000 65535 f\r\n';
    for (const [num, off] of offsets) out += `${num} 1\n${String(off).padStart(10, '0')} 00000 n\r\n`;
    out += `trailer\n<< /Size ${size} ${rev.trailer}${prev != null ? ` /Prev ${prev}` : ''} >>\nstartxref\n${xrefAt}\n%%EOF\n`;
    prev = xrefAt;
  }
  return Buffer.from(out, 'latin1');
}

export function makeSamplePdf() {
  const page = content();
  // Like Chrome: no /ID in the trailer.
  const trailer = '/Root 1 0 R /Info 7 0 R';
  return writePdf([
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> /Contents 4 0 R >>'],
        [4, `<< /Length ${page.length} >>\nstream\n${page}\nendstream`],
        [5, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'],
        [6, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>'],
        [7, info({ author: SAMPLE.olderAuthor, modified: SAMPLE.created })],
      ],
      trailer,
    },
    {
      objects: [[7, info({ author: SAMPLE.author, modified: SAMPLE.modified })]],
      trailer,
    },
  ]);
}

// ---------------------------------------------------------------- Word sample

// The story: a cover letter written in LibreOffice on a Mac. Jane's
// account says "Jane Doe", but the last save came from a profile called
// "J. Doe (draft)", the Company field still names her current employer, and
// she left herself a comment. metaset can change the first two; the
// comment-author note shows that it leaves comments alone.
export const SAMPLE_DOCX = {
  title: 'Cover letter – Sample & Co.',
  creator: 'Jane Doe',
  lastModifiedBy: 'J. Doe (draft)',
  commentAuthor: 'Jane Doe',
  company: 'Example Widgets Ltd.',
  application: 'LibreOffice/26.8.3.1$MacOSX_AARCH64 LibreOffice_project/861effc5289d539f15c4c18d1ba8579ffd78728b',
  appVersion: '15.0000',
  created: '2026-11-03T09:15:12Z',
  modified: '2026-11-10T17:42:33Z',
  revision: '7',
  totalTime: '42',
};

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const LETTER = [
  'Jane Doe',
  'jane.doe@example.com',
  '10 November 2026',
  'Dear hiring team,',
  ['I am applying for the role of lead product designer at Sample & Co. ', 'For the last three years I have designed booking tools used by 40,000 people a week.', ' I would bring the same care for research and detail to your team.'],
  'I would be glad to show you some of that work in person.',
  'Kind regards,',
  'Jane Doe',
];

const run = (t) => `<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;

function documentXml() {
  const paras = LETTER.map((p) => {
    if (typeof p === 'string') return `<w:p>${run(p)}</w:p>`;
    const [before, commented, after] = p;
    return `<w:p>${run(before)}<w:commentRangeStart w:id="0"/>${run(commented)}<w:commentRangeEnd w:id="0"/>`
      + `<w:r><w:commentReference w:id="0"/></w:r>${run(after)}</w:p>`;
  });
  return `${XML_HEAD}<w:document xmlns:w="${W}"><w:body>${paras.join('')}`
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    + '</w:body></w:document>';
}

const commentsXml = () => `${XML_HEAD}<w:comments xmlns:w="${W}">`
  + `<w:comment w:id="0" w:author="${esc(SAMPLE_DOCX.commentAuthor)}" w:date="2026-11-10T17:40:00Z" w:initials="JD">`
  + `<w:p>${run('Too long? Cut the number if I need the space.')}</w:p></w:comment></w:comments>`;

// core.xml in the order LibreOffice writes it.
const coreXml = () => `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" `
  + 'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
  + 'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
  + `<dcterms:created xsi:type="dcterms:W3CDTF">${SAMPLE_DOCX.created}</dcterms:created>`
  + `<dc:creator>${esc(SAMPLE_DOCX.creator)}</dc:creator>`
  + `<cp:lastModifiedBy>${esc(SAMPLE_DOCX.lastModifiedBy)}</cp:lastModifiedBy>`
  + `<dcterms:modified xsi:type="dcterms:W3CDTF">${SAMPLE_DOCX.modified}</dcterms:modified>`
  + `<cp:revision>${SAMPLE_DOCX.revision}</cp:revision>`
  + `<dc:title>${esc(SAMPLE_DOCX.title)}</dc:title>`
  + '</cp:coreProperties>';

const appXml = () => `${XML_HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" `
  + 'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
  + `<TotalTime>${SAMPLE_DOCX.totalTime}</TotalTime>`
  + `<Application>${esc(SAMPLE_DOCX.application)}</Application>`
  + `<AppVersion>${SAMPLE_DOCX.appVersion}</AppVersion>`
  + '<Pages>1</Pages>'
  + `<Company>${esc(SAMPLE_DOCX.company)}</Company>`
  + '</Properties>';

const contentTypesXml = () => `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
  + '<Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
  + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
  + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
  + '</Types>';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relsXml = (rels) => `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
  + rels.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('')
  + '</Relationships>';

export function makeSampleDocx() {
  // Every entry dated 1980-01-01 00:00 (writeZip's default, as Office does),
  // so the output is the same bytes on every run.
  return Buffer.from(writeZip([
    { name: '[Content_Types].xml', data: contentTypesXml() },
    { name: '_rels/.rels', data: relsXml([
      ['rId1', `${REL}/officeDocument`, 'word/document.xml'],
      ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'],
      ['rId3', `${REL}/extended-properties`, 'docProps/app.xml'],
    ]) },
    { name: 'word/document.xml', data: documentXml() },
    { name: 'word/_rels/document.xml.rels', data: relsXml([['rId1', `${REL}/comments`, 'comments.xml']]) },
    { name: 'word/comments.xml', data: commentsXml() },
    { name: 'docProps/core.xml', data: coreXml() },
    { name: 'docProps/app.xml', data: appXml() },
  ]));
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const dir = new URL('../examples/', import.meta.url);
  mkdirSync(dir, { recursive: true });
  for (const [name, bytes] of [['jane-doe-cv.pdf', makeSamplePdf()], ['jane-doe-cover-letter.docx', makeSampleDocx()]]) {
    writeFileSync(new URL(name, dir), bytes);
    console.log(`examples/${name} (${bytes.length} bytes)`);
  }
}
