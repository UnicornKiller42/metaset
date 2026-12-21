// SVG pictures keep who drew them and where. Office keeps an inserted SVG
// as it is (next to a PNG it draws from it). Inkscape writes the drawing's
// file name and folders into the root element (sodipodi:docname,
// sodipodi:docbase, inkscape:export-filename, sodipodi:absref on linked
// images) and an RDF <metadata> block with the creator; Illustrator puts XMP
// in <metadata> and its own editing copy in <i:pgf>. metaset reports them in
// media parts and cuts them out of the new copy; the drawing, comments and
// every other byte stay.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { svgMetadata, stripSvg, fileMetadata, stripFile, pictureType } from '../src/image-meta.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const L = (s) => Buffer.from(s, 'latin1');
const NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:sodipodi="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd" '
  + 'xmlns:inkscape="http://www.inkscape.org/namespaces/inkscape" xmlns:xlink="http://www.w3.org/1999/xlink" '
  + 'xmlns:i="http://ns.adobe.com/AdobeIllustrator/10.0/"';
const META = '<metadata id="metadata7"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#" xmlns:cc="http://creativecommons.org/ns#" '
  + 'xmlns:dc="http://purl.org/dc/elements/1.1/"><cc:Work rdf:about=""><dc:creator><cc:Agent><dc:title>Jane Svg Creator</dc:title>'
  + '</cc:Agent></dc:creator></cc:Work></rdf:RDF><metadata>nested</metadata></metadata>';
const PGF = '<i:pgf id="adobe_illustrator_pgf"><![CDATA[eJzLSM3JyVcozy/KSQEAGgQEXQ== Jane Svg Pgf </i:pgf> ]]></i:pgf>';
const ROOT_PATHS = ' sodipodi:docname="jane-logo-draft.svg"\n   sodipodi:docbase=\'/home/janesvg/Pictures\'  inkscape:export-filename = "/Users/janesvg/Desktop/logo.png"';
const IMAGE_PATH = ' sodipodi:absref="C:\\Users\\janesvg\\photo.png"';

// The parts that stay, and the SVG with the parts that go put back in.
const HEAD = '<?xml version="1.0" encoding="ISO-8859-1"?>\n<!-- Created with Inkscape (http://www.inkscape.org/) -->\n';
const keptSvg = () => L(`${HEAD}<svg ${NS} width="10" height="10" inkscape:version="1.3">\n  \n  \n`
  + '  <title>Caf\xe9 logo</title><rect width="10" height="10" fill="red" data-x="a>b"/>'
  + '<image xlink:href="photo.png" width="1" height="1"/><style><![CDATA[ rect { } /* <metadata>Jane Svg Cdata</metadata> */ ]]></style></svg>\n');
const leakySvg = () => L(`${HEAD}<svg ${NS} width="10" height="10"${ROOT_PATHS} inkscape:version="1.3">\n  ${META}\n  ${PGF}\n`
  + '  <title>Caf\xe9 logo</title><rect width="10" height="10" fill="red" data-x="a>b"/>'
  + `<image xlink:href="photo.png"${IMAGE_PATH} width="1" height="1"/><style><![CDATA[ rect { } /* <metadata>Jane Svg Cdata</metadata> */ ]]></style></svg>\n`);
const LEAKS = ['Jane Svg Creator', 'Jane Svg Pgf', 'jane-logo-draft', '/home/janesvg', '/Users/janesvg', 'C:\\Users\\janesvg'];
const has = (bytes, s) => Buffer.from(bytes).includes(L(s));

describe('SVG metadata', () => {
  test('stripSvg cuts out <metadata>, <i:pgf> and the file paths and keeps every other byte', () => {
    const input = new Uint8Array(leakySvg());
    assert.equal(pictureType(input), 'svg');
    assert.deepEqual(svgMetadata(input).sort(), ['Illustrator data', 'SVG metadata', 'file paths']);
    assert.deepEqual(fileMetadata(input).sort(), ['Illustrator data', 'SVG metadata', 'file paths']);
    const out = stripSvg(input);
    assert.deepEqual(Buffer.from(out), keptSvg());
    assert.deepEqual(Buffer.from(stripFile(input)), keptSvg());
    for (const v of LEAKS) assert.ok(!has(out, v), v);
    assert.deepEqual(svgMetadata(out), []);
    assert.equal(stripSvg(out), null);
  });

  test('an empty <metadata/> or one with only spaces is not reported', () => {
    for (const m of ['<metadata/>', '<metadata id="m"> \n </metadata>', '<svg:metadata></svg:metadata>']) {
      const input = new Uint8Array(L(`<svg ${NS} xmlns:svg="http://www.w3.org/2000/svg">${m}<rect/></svg>`));
      assert.deepEqual(svgMetadata(input), [], m);
      assert.equal(stripSvg(input), null, m);
    }
    const prefixed = new Uint8Array(L(`<svg:svg ${NS} xmlns:svg="http://www.w3.org/2000/svg"><svg:metadata>Jane Svg Prefix</svg:metadata><svg:rect/></svg:svg>`));
    assert.deepEqual(svgMetadata(prefixed), ['SVG metadata']);
    assert.ok(!has(stripSvg(prefixed), 'Jane Svg Prefix'));
  });

  test('prefixes are resolved by namespace, as in a file saved again by another app', () => {
    const ns = 'xmlns="http://www.w3.org/2000/svg" xmlns:ns1="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd" '
      + 'xmlns:ns2="http://www.inkscape.org/namespaces/inkscape" xmlns:ai="http://ns.adobe.com/AdobeIllustrator/10.0/"';
    const kept = `<svg ${ns} ns2:version="1.3"><rect/><g xmlns:sp="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd"><image href="photo.png"/></g></svg>`;
    const input = new Uint8Array(L(`<svg ${ns} ns1:docname="jane-resaved.svg" ns2:version="1.3" ns2:export-filename="/Users/janesvg/out.png">`
      + '<ai:pgf>Jane Svg Ai</ai:pgf><rect/><g xmlns:sp="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd">'
      + '<image href="photo.png" sp:absref="/Users/janesvg/photo.png"/></g></svg>'));
    assert.deepEqual(svgMetadata(input).sort(), ['Illustrator data', 'file paths']);
    assert.deepEqual(Buffer.from(stripSvg(input)), L(kept));
    // The usual prefixes bound to another namespace are not Inkscape's.
    const other = new Uint8Array(L('<svg xmlns="http://www.w3.org/2000/svg" xmlns:sodipodi="http://example.com/other" xmlns:i="http://example.com/i" '
      + 'sodipodi:docname="kept.svg"><i:pgf>kept</i:pgf><g xmlns:sodipodi="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd" sodipodi:docname="Jane"/></svg>'));
    assert.deepEqual(svgMetadata(other), ['file paths']);
    const out = Buffer.from(stripSvg(other)).toString('latin1');
    assert.ok(out.includes('sodipodi:docname="kept.svg"') && out.includes('<i:pgf>kept</i:pgf>') && !out.includes('Jane'));
  });

  test('Illustrator binds its prefixes through DOCTYPE entities, and <i:pgf> still goes', () => {
    const doctype = '<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd" [\n'
      + '\t<!ENTITY ns_extend "http://ns.adobe.com/Extensibility/1.0/">\n\t<!ENTITY ns_ai "http://ns.adobe.com/AdobeIllustrator/10.0/">\n'
      + "\t<!ENTITY ns_other 'http://example.com/other'>\n]>\n";
    const body = (pgf) => '<?xml version="1.0" encoding="utf-8"?>\n<!-- Generator: Adobe Illustrator 16.0.0, SVG Export Plug-In -->\n'
      + `${doctype}<svg version="1.1" xmlns:x="&ns_extend;" xmlns:i="&ns_ai;" xmlns:o="&ns_other;" xmlns="http://www.w3.org/2000/svg">\n`
      + '<switch><foreignObject requiredExtensions="&ns_ai;" width="1" height="1"><i:pgfRef xlink:href="#adobe_illustrator_pgf"></i:pgfRef></foreignObject>'
      + '<g i:extraneous="self"><rect width="10" height="10"/></g></switch>\n<o:pgf>kept</o:pgf>\n'
      + `${pgf}\n</svg>\n`;
    const input = new Uint8Array(L(body('<i:pgf id="adobe_illustrator_pgf"><![CDATA[ Jane Svg Entity ]]></i:pgf>')));
    assert.deepEqual(svgMetadata(input), ['Illustrator data']);
    const out = stripSvg(input);
    assert.deepEqual(Buffer.from(out), L(body('')));
    assert.deepEqual(svgMetadata(out), []);
  });

  test('other XML, a broken SVG and a clean one are left alone', () => {
    const xml = new Uint8Array(L('<?xml version="1.0"?><root><metadata>Jane Svg Other</metadata></root>'));
    assert.equal(pictureType(xml), 'svg');
    assert.deepEqual(svgMetadata(xml), []);
    assert.equal(stripSvg(xml), null);
    const open = new Uint8Array(L(`<svg ${NS}><metadata>Jane Svg Open<rect/></svg>`));
    assert.deepEqual(svgMetadata(open), [], 'metadata never closed');
    assert.equal(stripSvg(open), null);
    assert.equal(stripSvg(new Uint8Array(keptSvg())), null);
    assert.equal(pictureType(new Uint8Array(L('just some text here'))), null);
  });
});

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="svg" ContentType="image/svg+xml"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
const DOC = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';

function svgDocx() {
  const t = { time: 0x6000, date: 0x5a21 };
  return writeZip([
    { name: '[Content_Types].xml', data: CT, ...t },
    { name: '_rels/.rels', data: RELS, ...t },
    { name: 'word/document.xml', data: DOC, ...t },
    { name: 'word/media/image1.svg', data: new Uint8Array(leakySvg()), method: 8, ...t },
    { name: 'word/media/image2.svg', data: new Uint8Array(keptSvg()), method: 0, ...t },
  ]);
}
const raw = (bytes, name) => {
  const e = readZip(bytes).entries.find((x) => x.name === name);
  return Buffer.from(bytes.subarray(e.localOffset, e.rawEnd));
};

describe('SVG in Office media', () => {
  test('readOfficeMetadata reports an SVG that carries metadata or file paths', async () => {
    const input = svgDocx();
    const w = readOfficeMetadata(input).warnings.find((x) => x.type === 'image-camera-data');
    assert.ok(w);
    assert.deepEqual(w.parts, ['word/media/image1.svg']);
    assert.deepEqual(w.kinds, ['Illustrator data', 'SVG metadata', 'file paths']);
    assert.equal(w.dropped, true);
    const doc = await openFile('logo.docx', input);
    assert.match(doc.hidden.find((n) => n.type === 'image-camera-data').text, /^A picture in this document carries camera data/);
  });

  test('a save leaves them out; the clean SVG is copied byte for byte', () => {
    const input = svgDocx();
    for (const options of [{}, { removeAll: true }]) {
      const out = writeOfficeMetadata(input, {}, options);
      const z = readZip(out);
      for (const v of LEAKS) for (const e of z.entries) assert.ok(!has(e.read(), v), `${v} in ${e.name}`);
      assert.deepEqual(Buffer.from(z.entries.find((e) => e.name === 'word/media/image1.svg').read()), keptSvg());
      assert.deepEqual(raw(out, 'word/media/image2.svg'), raw(input, 'word/media/image2.svg'));
      assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'image-camera-data'), undefined);
    }
  });

  test('keepImageMeta copies the SVG as it is', () => {
    const input = svgDocx();
    const out = writeOfficeMetadata(input, {}, { keepImageMeta: true });
    assert.deepEqual(raw(out, 'word/media/image1.svg'), raw(input, 'word/media/image1.svg'));
  });
});
