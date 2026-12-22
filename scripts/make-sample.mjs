// Writes the files behind the sample buttons, with no dependencies:
//   examples/jane-doe-cv.pdf             "Try the sample CV" (a tiny hand-written PDF writer)
//   examples/jane-doe-cover-letter.docx  "Try the sample cover letter" (hand-written XML, zipped by src/zip.js)
// Every name, address and date in them is made up.
//
//   node scripts/make-sample.mjs
//
// The story the file tells: a CV saved from Chrome as "J. Doe (draft)",
// then edited once more by a tool that appended an incremental update with
// the author "Jane Doe". The draft name is still inside the file, which is
// what metaset's read-back check should show is gone from the new copy.
// The output is the same bytes on every run.
//
// Both samples also carry a small profile photo (a flat-colour JPEG made
// below) with EXIF from a made-up camera: make and model, a serial number,
// the owner, a GPS point in the ocean near 0°N 0°E and the editing app. The
// CV has a skills chart included the way pdfTeX includes a PDF figure, with
// the figure's own Info and file name (/PTEX.InfoDict, /PTEX.FileName); the
// cover letter links to a file on Jane's own computer.

import { writeFileSync, mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { writeZip } from '../src/zip.js';

// ---------------------------------------------------------------- the photo

// EXIF: a big-endian TIFF with IFD0, an Exif IFD and a GPS IFD.
// entries: [tag, type, value]; type 1 BYTE (array), 2 ASCII (string),
// 4 LONG (number, or { ifd: i } for a pointer to IFD i), 5 RATIONAL ([[n, d]]).
function tiff(ifds) {
  const SIZE = { 1: 1, 2: 1, 4: 4, 5: 8 };
  const count = ([, type, v]) => (type === 2 ? v.length + 1 : type === 4 ? 1 : v.length);
  const extra = (e) => {
    const n = count(e) * SIZE[e[1]];
    return n > 4 ? n + (n & 1) : 0;
  };
  const starts = [];
  let at = 8;
  for (const entries of ifds) {
    starts.push(at);
    at += 2 + entries.length * 12 + 4 + entries.reduce((n, e) => n + extra(e), 0);
  }
  const out = Buffer.alloc(at);
  out.write('MM\0\x2a', 0, 'latin1');
  out.writeUInt32BE(8, 4);
  ifds.forEach((entries, i) => {
    let o = starts[i];
    let data = o + 2 + entries.length * 12 + 4;
    out.writeUInt16BE(entries.length, o);
    o += 2;
    for (const e of [...entries].sort((a, b) => a[0] - b[0])) {
      const [tag, type, v] = e;
      let bytes;
      if (type === 1) bytes = Buffer.from(v);
      else if (type === 2) bytes = Buffer.from(`${v}\0`, 'latin1');
      else if (type === 4) {
        bytes = Buffer.alloc(4);
        bytes.writeUInt32BE(typeof v === 'number' ? v : starts[v.ifd]);
      } else {
        bytes = Buffer.alloc(v.length * 8);
        v.forEach(([n, d], k) => {
          bytes.writeUInt32BE(n, k * 8);
          bytes.writeUInt32BE(d, k * 8 + 4);
        });
      }
      out.writeUInt16BE(tag, o);
      out.writeUInt16BE(type, o + 2);
      out.writeUInt32BE(count(e), o + 4);
      if (bytes.length <= 4) bytes.copy(out, o + 8);
      else {
        out.writeUInt32BE(data, o + 8);
        bytes.copy(out, data);
        data += extra(e);
      }
      o += 12;
    }
    out.writeUInt32BE(0, o); // no next IFD
  });
  return out;
}

export const PHOTO = {
  make: 'Fictocam',
  model: 'Fictocam Z-1',
  serial: 'FZ1-0000-4242',
  owner: 'Jane Doe',
  software: 'Photo Editor 3.1',
  taken: '2026:10:28 09:41:07',
  // 0°0'3.6" N, 0°0'3.6" E: open sea in the Gulf of Guinea, near 0°N 0°E.
  latitude: [[0, 1], [0, 1], [36, 10]],
  longitude: [[0, 1], [0, 1], [36, 10]],
};

const exif = () => tiff([
  [
    [0x010f, 2, PHOTO.make], [0x0110, 2, PHOTO.model], [0x0131, 2, PHOTO.software], [0x0132, 2, PHOTO.taken],
    [0x8769, 4, { ifd: 1 }], [0x8825, 4, { ifd: 2 }],
  ],
  [[0x9003, 2, PHOTO.taken], [0xa430, 2, PHOTO.owner], [0xa431, 2, PHOTO.serial]],
  [[0x0000, 1, [2, 3, 0, 0]], [0x0001, 2, 'N'], [0x0002, 5, PHOTO.latitude], [0x0003, 2, 'E'], [0x0004, 5, PHOTO.longitude]],
]);

const segment = (marker, body) => {
  const b = Buffer.isBuffer(body) ? body : Buffer.from(body, 'latin1');
  return Buffer.concat([Buffer.from([0xff, marker, (b.length + 2) >> 8, (b.length + 2) & 0xff]), b]);
};

// A 96x96 baseline JPEG, one flat colour per 8x8 block: a person's outline
// (head and shoulders) on a pale background. Every block holds only its DC
// value, so the scan is a few bits per block. With the DC quantiser at 8, a
// coefficient c gives the sample value c + 128.
export function makePhoto() {
  const SIDE = 12; // blocks
  const ycc = ([r, g, b]) => [
    0.299 * r + 0.587 * g + 0.114 * b,
    128 - 0.168736 * r - 0.331264 * g + 0.5 * b,
    128 + 0.5 * r - 0.418688 * g - 0.081312 * b,
  ].map((x) => Math.round(x) - 128);
  const BACK = ycc([200, 225, 230]);
  const FIGURE = ycc([70, 90, 110]);
  const inside = (x, y) => (x - 6) ** 2 + (y - 4.5) ** 2 <= 2.4 ** 2 || ((x - 6) / 4.6) ** 2 + ((y - 12.2) / 4.2) ** 2 <= 1;

  // Huffman: the standard DC table (categories 0 to 11) and an AC table
  // with only end of block.
  const DC_BITS = [0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0];
  const dcCode = [];
  let code = 0;
  let sym = 0;
  DC_BITS.forEach((n, i) => {
    for (let k = 0; k < n; k++) dcCode[sym++] = [code++, i + 1];
    code <<= 1;
  });

  const bytes = [];
  let acc = 0;
  let nbits = 0;
  const put = (value, len) => {
    for (let i = len - 1; i >= 0; i--) {
      acc = (acc << 1) | ((value >> i) & 1);
      if (++nbits === 8) {
        bytes.push(acc);
        if (acc === 0xff) bytes.push(0); // byte stuffing
        acc = 0;
        nbits = 0;
      }
    }
  };
  const pred = [0, 0, 0];
  for (let by = 0; by < SIDE; by++) {
    for (let bx = 0; bx < SIDE; bx++) {
      const colour = inside(bx + 0.5, by + 0.5) ? FIGURE : BACK;
      for (let c = 0; c < 3; c++) {
        const diff = colour[c] - pred[c];
        pred[c] = colour[c];
        const cat = diff === 0 ? 0 : Math.floor(Math.log2(Math.abs(diff))) + 1;
        put(...dcCode[cat]);
        if (cat) put(diff > 0 ? diff : diff + (1 << cat) - 1, cat);
        put(0, 1); // end of block
      }
    }
  }
  if (nbits) put(0x7f, 8 - nbits); // pad with ones

  const px = SIDE * 8;
  return Buffer.concat([
    Buffer.from([0xff, 0xd8]),
    segment(0xe0, 'JFIF\0\x01\x01\x01\0\x48\0\x48\0\0'),
    segment(0xe1, Buffer.concat([Buffer.from('Exif\0\0', 'latin1'), exif()])),
    segment(0xdb, Buffer.from([0, 8, ...new Array(63).fill(1)])),
    segment(0xc0, Buffer.from([8, px >> 8, px & 0xff, px >> 8, px & 0xff, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0])),
    segment(0xc4, Buffer.from([0x00, ...DC_BITS, ...Array.from({ length: 12 }, (_, i) => i)])),
    segment(0xc4, Buffer.from([0x10, 1, ...new Array(15).fill(0), 0x00])),
    segment(0xda, Buffer.from([3, 1, 0x00, 2, 0x00, 3, 0x00, 0, 63, 0])),
    Buffer.from(bytes),
    Buffer.from([0xff, 0xd9]),
  ]);
}

// ---------------------------------------------------------------- PDF sample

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
  // The photo top right, the skills chart next to the skills.
  return `${out}ET\nq 96 0 0 96 427 652 cm /Im1 Do Q\nq 1 0 0 1 400 430 cm /Fm1 Do Q`;
}

// The skills chart: three bars, included like pdfTeX includes a PDF
// figure, with that file's Info and path copied onto the form.
export const FIGURE = {
  file: 'C:/Users/jdoe/Desktop/cv/figures/skills-chart.pdf',
  author: 'Jane Doe',
  creator: 'Fictional Charts 2.4',
  created: "D:20261027201500+01'00'",
};
const FIGURE_DRAWING = '0.27 0.35 0.43 rg 0 30 120 8 re f 0 15 90 8 re f 0 0 105 8 re f';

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
  const photo = makePhoto();
  // Like Chrome: no /ID in the trailer.
  const trailer = '/Root 1 0 R /Info 7 0 R';
  return writePdf([
    {
      objects: [
        [1, '<< /Type /Catalog /Pages 2 0 R >>'],
        [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
        [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R /F2 6 0 R >> /XObject << /Im1 8 0 R /Fm1 9 0 R >> >> /Contents 4 0 R >>'],
        [4, `<< /Length ${page.length} >>\nstream\n${page}\nendstream`],
        [5, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'],
        [6, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>'],
        [7, info({ author: SAMPLE.olderAuthor, modified: SAMPLE.created })],
        [8, `<< /Type /XObject /Subtype /Image /Width 96 /Height 96 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${photo.length} >>\nstream\n${photo.toString('latin1')}\nendstream`],
        [9, `<< /Type /XObject /Subtype /Form /BBox [0 0 120 38] /PTEX.FileName ${lit(FIGURE.file)} /PTEX.PageNumber 1 /PTEX.InfoDict 10 0 R /Length ${FIGURE_DRAWING.length} >>\nstream\n${FIGURE_DRAWING}\nendstream`],
        [10, `<< /Author ${lit(FIGURE.author)} /Creator ${lit(FIGURE.creator)} /Producer ${lit(FIGURE.creator)} /CreationDate ${lit(FIGURE.created)} >>`],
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
// comment-author note shows that it leaves comments alone. Her photo still
// has the camera's EXIF, and the link to her portfolio points to the copy
// on her own computer (C:\Users\jdoe\Documents\portfolio.pdf).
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
  link: 'file:///C:/Users/jdoe/Documents/portfolio.pdf',
};

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const LETTER = [
  { photo: true },
  'Jane Doe',
  'jane.doe@example.com',
  '10 November 2026',
  'Dear hiring team,',
  ['I am applying for the role of lead product designer at Sample & Co. ', 'For the last three years I have designed booking tools used by 40,000 people a week.', ' I would bring the same care for research and detail to your team.'],
  { link: ['My portfolio is attached as ', 'portfolio.pdf', '.'] },
  'I would be glad to show you some of that work in person.',
  'Kind regards,',
  'Jane Doe',
];

const run = (t) => `<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;

// The photo, 0.75 inch square, inline as LibreOffice writes it (shortened).
const EMU = 685800;
const drawing = () => '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
  + `<wp:extent cx="${EMU}" cy="${EMU}"/><wp:docPr id="1" name="Image1" descr="Profile photo"/>`
  + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
  + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Image1"/><pic:cNvPicPr/></pic:nvPicPr>'
  + '<pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
  + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${EMU}" cy="${EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
  + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

function documentXml() {
  const paras = LETTER.map((p) => {
    if (typeof p === 'string') return `<w:p>${run(p)}</w:p>`;
    if (p.photo) return `<w:p>${drawing()}</w:p>`;
    if (p.link) {
      const [before, text, after] = p.link;
      return `<w:p>${run(before)}<w:hyperlink r:id="rId3">${run(text)}</w:hyperlink>${run(after)}</w:p>`;
    }
    const [before, commented, after] = p;
    return `<w:p>${run(before)}<w:commentRangeStart w:id="0"/>${run(commented)}<w:commentRangeEnd w:id="0"/>`
      + `<w:r><w:commentReference w:id="0"/></w:r>${run(after)}</w:p>`;
  });
  return `${XML_HEAD}<w:document xmlns:w="${W}" xmlns:r="${REL}" `
    + 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>'
    + `${paras.join('')}`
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
  + '<Default Extension="jpeg" ContentType="image/jpeg"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
  + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
  + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
  + '</Types>';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relsXml = (rels) => `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
  + rels.map(([id, type, target, mode]) => `<Relationship Id="${id}" Type="${type}" Target="${esc(target)}"${mode ? ` TargetMode="${mode}"` : ''}/>`).join('')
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
    { name: 'word/_rels/document.xml.rels', data: relsXml([
      ['rId1', `${REL}/comments`, 'comments.xml'],
      ['rId2', `${REL}/image`, 'media/image1.jpeg'],
      ['rId3', `${REL}/hyperlink`, SAMPLE_DOCX.link, 'External'],
    ]) },
    { name: 'word/comments.xml', data: commentsXml() },
    { name: 'word/media/image1.jpeg', data: makePhoto() },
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
