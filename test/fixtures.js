// Hand-written fixture PDFs, each with the metadata values that must not
// survive a rewrite.

import { makePdf, pages, stream } from './helpers.js';

const catalog = (extra = '') => [1, `<< /Type /Catalog /Pages 2 0 R ${extra} >>`];

const utf16hex = (s) => {
  let h = 'FEFF';
  for (const c of s) h += c.charCodeAt(0).toString(16).padStart(4, '0').toUpperCase();
  return `<${h}>`;
};

const OLD_XMP = `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about=""
    xmlns:dc="http://purl.org/dc/elements/1.1/"
    xmlns:xmp="http://ns.adobe.com/xap/1.0/"
    xmlns:pdf="http://ns.adobe.com/pdf/1.3/"
    xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/"
    xmlns:stEvt="http://ns.adobe.com/xap/1.0/sType/ResourceEvent#"
    xmp:CreatorTool="Xmp Writer Suite 7.1"
    pdf:Producer="Xmp Producer Engine 3.3">
   <dc:title><rdf:Alt><rdf:li xml:lang="x-default">Quarterly Draft</rdf:li></rdf:Alt></dc:title>
   <dc:creator><rdf:Seq><rdf:li>Xmp Only Person</rdf:li></rdf:Seq></dc:creator>
   <xmp:CreateDate>2012-03-04T05:06:07+01:00</xmp:CreateDate>
   <xmp:ModifyDate>2012-03-05T05:06:07+01:00</xmp:ModifyDate>
   <xmpMM:DocumentID>uuid:11111111-2222-3333-4444-555555555555</xmpMM:DocumentID>
   <xmpMM:InstanceID>uuid:66666666-7777-8888-9999-000000000000</xmpMM:InstanceID>
   <xmpMM:History><rdf:Seq><rdf:li rdf:parseType="Resource"><stEvt:action>saved</stEvt:action><stEvt:softwareAgent>Hidden History Editor</stEvt:softwareAgent></rdf:li></rdf:Seq></xmpMM:History>
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>`;

const PAGE_XMP = OLD_XMP.replace('Xmp Only Person', 'Page Level Person');

export const FIXTURES = {
  // One revision, all standard keys.
  basic: {
    pdf: () =>
      makePdf([
        {
          objects: [
            catalog(),
            ...pages(['Hello metaset']),
            [10, '<< /Title (Old Title Plain) /Author (Alice Oldauthor) /Subject (Old Subject Line) /Keywords (oldkw1, oldkw2) /Creator (OldCreator Writer 9) /Producer (OldProducer Lib 2.1) /CreationDate (D:20110203040506+01\'00\') /ModDate (D:20110304050607Z) >>'],
          ],
          trailer: '/Root 1 0 R /Info 10 0 R /ID [<0123456789ABCDEF0123456789ABCDEF> <0123456789ABCDEF0123456789ABCDEF>]',
        },
      ]),
    old: ['Old Title Plain', 'Alice Oldauthor', 'Old Subject Line', 'oldkw1', 'OldCreator Writer 9', 'OldProducer Lib 2.1', '20110203040506', '20110304050607', '0123456789ABCDEF0123456789ABCDEF'],
    derived: ['2011-02-03', '2011-03-04'],
    text: ['Hello metaset'],
  },

  // An incremental update replaced the Info dictionary; the first
  // revision's values are still in the original bytes.
  incremental: {
    pdf: () =>
      makePdf([
        {
          objects: [catalog(), ...pages(['First page', 'Second page']), [20, '<< /Author (Bob Firstrevision) /Producer (Ancient Producer 0.9) /CreationDate (D:20090102030405-05\'00\') >>']],
          trailer: '/Root 1 0 R /Info 20 0 R',
        },
        {
          objects: [[20, '<< /Author (Carol Secondrevision) /Producer (Newer Producer 1.5) /Creator (Middle Creator App) /CreationDate (D:20090102030405-05\'00\') /ModDate (D:20100607080910-05\'00\') >>']],
          trailer: '/Root 1 0 R /Info 20 0 R',
        },
      ]),
    old: ['Bob Firstrevision', 'Ancient Producer 0.9', 'Carol Secondrevision', 'Newer Producer 1.5', 'Middle Creator App', '20090102030405', '20100607080910'],
    text: ['First page', 'Second page'],
  },

  // Catalog, pages and Info packed in an object stream, xref stream, and
  // compressed content.
  objstm: {
    pdf: () =>
      makePdf(
        [
          {
            objects: pages(['Packed objects'], { flate: true }).filter(([n]) => n === 4),
            objStm: {
              num: 30,
              objects: [catalog(), ...pages(['Packed objects']).filter(([n]) => n !== 4), [11, '<< /Author (Dave Packedauthor) /Producer (Stream Producer 4.4) /Creator (Stream Creator 5.5) /CreationDate (D:20130101000000Z) /ModDate (D:20130202000000Z) >>']],
            },
            xrefStream: 31,
            trailer: '/Root 1 0 R /Info 11 0 R',
          },
          {
            objects: [[11, '<< /Author (Erin Laterauthor) /Producer (Stream Producer 4.4) /Creator (Stream Creator 5.5) /CreationDate (D:20130101000000Z) /ModDate (D:20130303000000Z) >>']],
            xrefStream: 32,
            trailer: '/Root 1 0 R /Info 11 0 R',
          },
        ],
        { version: '1.5' },
      ),
    old: ['Dave Packedauthor', 'Erin Laterauthor', 'Stream Producer 4.4', 'Stream Creator 5.5', '20130101000000', '20130202000000', '20130303000000'],
    text: ['Packed objects'],
  },

  // XMP in the catalog (compressed) with fields Info lacks, and another
  // XMP packet on the page.
  xmp: {
    pdf: () => {
      const ps = pages(['With XMP']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Metadata 13 0 R')] : [n, b]));
      return makePdf([
        {
          objects: [
            catalog('/Metadata 12 0 R'),
            ...ps,
            [10, '<< /Title (Quarterly Draft) /Author (Xmp Only Person) /Producer (Xmp Producer Engine 3.3) /Creator (Xmp Writer Suite 7.1) /CreationDate (D:20120304050607+01\'00\') /ModDate (D:20120305050607+01\'00\') >>'],
            [12, stream('/Type /Metadata /Subtype /XML', OLD_XMP, { flate: true })],
            [13, stream('/Type /Metadata /Subtype /XML', PAGE_XMP)],
          ],
          trailer: '/Root 1 0 R /Info 10 0 R',
        },
      ]);
    },
    old: ['Quarterly Draft', 'Xmp Only Person', 'Page Level Person', 'Xmp Producer Engine 3.3', 'Xmp Writer Suite 7.1', 'Hidden History Editor', '2012-03-04', '2012-03-05', '20120304', '20120305', '11111111-2222-3333-4444-555555555555', '66666666-7777-8888-9999-000000000000'],
    text: ['With XMP'],
  },

  // Non-ASCII values: UTF-16BE author, PDFDocEncoding title with escapes.
  unicode: {
    pdf: () =>
      makePdf([
        {
          objects: [
            catalog(),
            ...pages(['Unicode test']),
            [10, `<< /Author ${utf16hex('Jürgen Müller')} /Title (Caf\\351 \\204 Men\\374) /Creator <4F6C6420C3A9646974> /Producer (Old\\040Prod\\
uction) /CreationDate (D:20150607080910+02'00') >>`],
          ],
          trailer: '/Root 1 0 R /Info 10 0 R',
        },
      ]),
    old: ['Jürgen Müller', 'Jürgen', 'Müller', 'Old \u00c3\u00a9dit', '20150607080910'],
    // Only escaped in the input, so not findable there as plain text.
    derived: ['Café — Menü', 'Café', 'Menü', 'Old Production', '2015-06-07'],
    text: ['Unicode test'],
  },

  // A custom Info key.
  custom: {
    pdf: () =>
      makePdf([
        {
          objects: [catalog(), ...pages(['Custom keys']), [10, '<< /Author (Frank Customauthor) /Company (Oldco Holdings) /Department (Secret Dept Nine) /SourceModified (D:20160101000000) >>']],
          trailer: '/Root 1 0 R /Info 10 0 R',
        },
      ]),
    old: ['Frank Customauthor', 'Oldco Holdings', 'Secret Dept Nine', '20160101000000'],
    text: ['Custom keys'],
  },

  // App private data on the page (as Illustrator writes it): /PieceInfo
  // pointing to a compressed stream, and /LastModified.
  appdata: {
    pdf: () => {
      const ps = pages(['App data']).map(([n, b]) =>
        n === 3 ? [n, b.replace('/Type /Page', "/Type /Page /LastModified (D:20140505060708+02'00') /PieceInfo << /Illustrator << /LastModified (D:20140505060708+02'00') /Private 15 0 R >> >>")] : [n, b]);
      return makePdf([
        {
          objects: [
            catalog(),
            ...ps,
            [10, "<< /Author (Hank Appdata) /Creator (Illustrator Old Version) /ModDate (D:20140505060708+02'00') >>"],
            [15, stream('', '%%Creator: Illustrator Old Version\n%%For: Hank Appdata\n%%Title: (secret-plan.ai)', { flate: true })],
          ],
          trailer: '/Root 1 0 R /Info 10 0 R',
        },
      ]);
    },
    old: ['Hank Appdata', 'Illustrator Old Version', 'secret-plan.ai', '20140505060708'],
    text: ['App data'],
  },
};

// Encrypted: a trailer /Encrypt is enough for metaset to stop.
export const encryptedPdf = () =>
  makePdf([
    {
      objects: [catalog(), ...pages(['x']), [10, '<< /Filter /Standard /V 1 /R 2 /O <00> /U <00> /P -4 >>']],
      trailer: '/Root 1 0 R /Encrypt 10 0 R /ID [<00112233445566778899AABBCCDDEEFF> <00112233445566778899AABBCCDDEEFF>]',
    },
  ]);

// Signed: a signature field with a value.
export const signedPdf = () =>
  makePdf([
    {
      objects: [
        catalog('/AcroForm << /Fields [10 0 R] /SigFlags 3 >>'),
        ...pages(['Signed doc']),
        [10, '<< /FT /Sig /T (Signature1) /V 11 0 R /Rect [0 0 0 0] /Subtype /Widget /P 3 0 R >>'],
        [11, '<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /ByteRange [0 10 20 30] /Contents <00> /Name (Signer Name) >>'],
        [12, '<< /Author (Signer Name) >>'],
      ],
      trailer: '/Root 1 0 R /Info 12 0 R',
    },
  ]);
