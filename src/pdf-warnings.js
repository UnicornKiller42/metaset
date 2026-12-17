// Things in a PDF that can name people or tell its history, outside the
// Info dictionary and the XMP packet: comment authors, attachments, filled
// form fields, document JavaScript, app private data on pages, XMP on
// images, camera data (EXIF and the like) inside JPEG images, and the Info
// that pdfTeX and LuaTeX copy from an included PDF figure (/PTEX.InfoDict,
// /PTEX.FileName). Read only: this module reports them. The writer leaves
// out /PieceInfo, /LastModified, nested XMP, the camera data and the figure
// Info, and on request (opt-in options of
// writeMetadata) changes comment authors or removes attachments and scripts.
//
//   pdfWarnings(doc) -> [{ type, message, names, count, ...extra }]
//
// The shape follows readOfficeMetadata().warnings so the UI can render both.

import { PDFDict, PDFName, PDFRef, PDFStream, PDFString } from './objects.js';
import { decodeText, parsePdfDate, partsToIso } from './text.js';
import { imageCodec, imageDataMetadata } from './image-meta.js';

const MAX_DEPTH = 64;
const MAX_NODES = 100000;

// Annotation subtypes that are markup annotations (ISO 32000-1, 12.5.6.2):
// they can carry /T (the author), /M, /Popup and /IRT (in reply to).
export const MARKUP = new Set([
  'Text', 'FreeText', 'Line', 'Square', 'Circle', 'Polygon', 'PolyLine', 'Highlight', 'Underline', 'Squiggly',
  'StrikeOut', 'Stamp', 'Caret', 'Ink', 'FileAttachment', 'Sound', 'Redact', 'Projection',
]);

const uniq = (a) => [...new Set(a.filter((x) => x != null && x !== ''))];

function textOf(doc, v) {
  v = doc.resolve(v);
  if (v instanceof PDFString) return decodeText(v.bytes).replace(/\0+$/, '').trim();
  if (v instanceof PDFName) return v.name;
  return '';
}

function dateOf(doc, v) {
  const s = textOf(doc, v);
  const p = s ? parsePdfDate(s) : null;
  return p ? partsToIso(p) : null;
}

// Values of a name tree: [[key, value]] (key as text).
function nameTree(doc, root) {
  const out = [];
  const seen = new Set();
  const walk = (node, depth) => {
    if (depth > MAX_DEPTH || out.length > MAX_NODES) return;
    if (node instanceof PDFRef) {
      if (seen.has(node.key)) return;
      seen.add(node.key);
    }
    const d = doc.resolve(node);
    if (!(d instanceof PDFDict)) return;
    const names = doc.resolve(d.get('Names'));
    if (Array.isArray(names)) {
      for (let i = 0; i + 1 < names.length; i += 2) out.push([textOf(doc, names[i]), names[i + 1]]);
    }
    const kids = doc.resolve(d.get('Kids'));
    if (Array.isArray(kids)) for (const k of kids) walk(k, depth + 1);
  };
  walk(root, 0);
  return out;
}

// Every page dictionary, in order, with a guard against loops.
function pageDicts(doc, catalog) {
  const out = [];
  const seen = new Set();
  const walk = (node, depth) => {
    if (depth > MAX_DEPTH || out.length > MAX_NODES) return;
    if (node instanceof PDFRef) {
      if (seen.has(node.key)) return;
      seen.add(node.key);
    }
    const d = doc.resolve(node);
    if (!(d instanceof PDFDict)) return;
    const kids = doc.resolve(d.get('Kids'));
    if (Array.isArray(kids) && d.nameOf('Type') !== 'Page') for (const k of kids) walk(k, depth + 1);
    else out.push(d);
  };
  walk(catalog.get('Pages'), 0);
  return out;
}

// An attached file from a file specification: { name, created, modified }.
function fileSpec(doc, fs, fallbackName) {
  const d = doc.resolve(fs);
  if (d instanceof PDFString) return { name: textOf(doc, d) || fallbackName, created: null, modified: null };
  if (!(d instanceof PDFDict)) return null;
  const name = textOf(doc, d.get('UF')) || textOf(doc, d.get('F')) || textOf(doc, d.get('DOS'))
    || textOf(doc, d.get('Mac')) || textOf(doc, d.get('Unix')) || fallbackName || 'unnamed file';
  let created = null;
  let modified = null;
  const ef = doc.resolve(d.get('EF'));
  if (ef instanceof PDFDict) {
    for (const key of ['UF', 'F', 'DOS', 'Mac', 'Unix']) {
      const s = doc.resolve(ef.get(key));
      if (!(s instanceof PDFStream)) continue;
      const params = doc.resolve(s.dict.get('Params'));
      if (params instanceof PDFDict) {
        created = dateOf(doc, params.get('CreationDate'));
        modified = dateOf(doc, params.get('ModDate'));
      }
      break;
    }
  }
  return { name, created, modified };
}

const isScriptAction = (doc, a) => {
  const d = doc.resolve(a);
  return d instanceof PDFDict && d.nameOf('S') === 'JavaScript';
};

// A form field value that counts as filled in.
function filled(doc, v) {
  v = doc.resolve(v);
  if (v instanceof PDFString) return v.bytes.length > 0;
  if (v instanceof PDFName) return v.name !== 'Off' && v.name !== '';
  if (Array.isArray(v)) return v.length > 0;
  if (v instanceof PDFStream) return v.data.length > 0; // rich text value
  return false;
}

function countFilledFields(doc, catalog) {
  const form = doc.resolve(catalog.get('AcroForm'));
  if (!(form instanceof PDFDict)) return 0;
  let n = 0;
  const seen = new Set();
  const visit = (fields, inheritedFT, depth) => {
    if (!Array.isArray(fields) || depth > MAX_DEPTH) return;
    for (const ref of fields) {
      if (ref instanceof PDFRef) {
        if (seen.has(ref.key)) continue;
        seen.add(ref.key);
      }
      const f = doc.resolve(ref);
      if (!(f instanceof PDFDict)) continue;
      const ft = f.nameOf('FT') ?? inheritedFT;
      // Signatures are reported as such elsewhere; buttons only push.
      if (ft !== 'Sig' && f.has('V') && filled(doc, f.get('V'))) n++;
      visit(doc.resolve(f.get('Kids')), ft, depth + 1);
    }
  };
  visit(doc.resolve(form.get('Fields')), undefined, 0);
  return n;
}

function countScripts(doc, catalog) {
  let n = 0;
  const names = doc.resolve(catalog.get('Names'));
  if (names instanceof PDFDict) n += nameTree(doc, names.get('JavaScript')).length;
  if (isScriptAction(doc, catalog.get('OpenAction'))) n++;
  const aa = doc.resolve(catalog.get('AA'));
  if (aa instanceof PDFDict) for (const k of aa.keys()) if (isScriptAction(doc, aa.get(k))) n++;
  return n;
}

// Images (and form drawings' images, and page thumbnails), counted once each:
// { xmp: with their own XMP packet, camera: with metadata inside the image
// data, kinds: what that is ('EXIF', 'XMP', 'Photoshop', 'comment'...),
// figures: forms with pdfTeX's /PTEX.* keys, figureNames: the authors in
// their /PTEX.InfoDict, figureFiles: their /PTEX.FileName }.
function imageFindings(doc, pages) {
  const found = new Set();
  const figures = new Set();
  const figureNames = [];
  const figureFiles = [];
  const camera = new Set();
  const kinds = new Set();
  const seen = new Set();
  const inData = (s, id) => {
    const k = imageDataMetadata(imageCodec(doc.resolve(s.dict.get('Filter'))), s.data);
    if (k.length) camera.add(id);
    for (const x of k) kinds.add(x);
  };
  const visitResources = (res, depth) => {
    res = doc.resolve(res);
    if (!(res instanceof PDFDict) || depth > 16) return;
    const xo = doc.resolve(res.get('XObject'));
    if (!(xo instanceof PDFDict)) return;
    for (const key of xo.keys()) {
      const ref = xo.get(key);
      const id = ref instanceof PDFRef ? ref.key : null;
      if (id) {
        if (seen.has(id)) continue;
        seen.add(id);
      }
      const s = doc.resolve(ref);
      if (!(s instanceof PDFStream)) continue;
      const sub = s.dict.nameOf('Subtype');
      if (sub === 'Image') {
        if (doc.resolve(s.dict.get('Metadata')) instanceof PDFStream) found.add(id ?? `${found.size}#direct`);
        inData(s, id ?? `${camera.size}#direct`);
      } else if (sub === 'Form') {
        if (s.dict.keys().some((k) => k.startsWith('PTEX.'))) {
          figures.add(id ?? `${figures.size}#direct`);
          const info = doc.resolve(s.dict.get('PTEX.InfoDict'));
          if (info instanceof PDFDict) figureNames.push(textOf(doc, info.get('Author')));
          figureFiles.push(textOf(doc, s.dict.get('PTEX.FileName')));
        }
        visitResources(s.dict.get('Resources'), depth + 1);
      }
    }
  };
  for (const p of pages) {
    visitResources(p.get('Resources'), 0);
    const thumb = p.get('Thumb');
    const t = doc.resolve(thumb);
    if (t instanceof PDFStream) inData(t, thumb instanceof PDFRef ? thumb.key : `${camera.size}#thumb`);
  }
  return {
    xmp: found.size, camera: camera.size, kinds: [...kinds].sort(), figures: figures.size, figureNames: uniq(figureNames), figureFiles: uniq(figureFiles),
  };
}

const listDates = (dates) => {
  const d = uniq(dates).sort();
  if (!d.length) return '';
  return d.length === 1 ? ` (dated ${d[0]})` : ` (dated ${d[0]} to ${d.at(-1)})`;
};

export function pdfWarnings(doc) {
  const warnings = [];
  const catalog = doc.catalog;
  if (!(catalog instanceof PDFDict)) return warnings;
  const pages = pageDicts(doc, catalog);

  // ---- annotations: authors, dates, attached files
  const authors = [];
  const dates = [];
  let commented = 0;
  const attached = [];
  const seenAnnots = new Set();
  const visitAnnot = (ref, depth) => {
    if (depth > 8) return;
    if (ref instanceof PDFRef) {
      if (seenAnnots.has(ref.key)) return;
      seenAnnots.add(ref.key);
    }
    const a = doc.resolve(ref);
    if (!(a instanceof PDFDict)) return;
    const sub = a.nameOf('Subtype');
    // A popup normally only shows its parent's text, but some apps give it a /T too.
    const who = MARKUP.has(sub) || sub === 'Popup' ? textOf(doc, a.get('T')) : '';
    if (MARKUP.has(sub) || who) {
      if (who) authors.push(who);
      const m = dateOf(doc, a.get('M')) ?? dateOf(doc, a.get('CreationDate'));
      if (m) dates.push(m);
      if (MARKUP.has(sub)) commented++;
    }
    if (sub === 'FileAttachment') {
      const f = fileSpec(doc, a.get('FS'), textOf(doc, a.get('Contents')));
      if (f) attached.push(f);
    }
    // Replies and popups the page's /Annots may not list.
    for (const k of ['IRT', 'Popup', 'Parent']) if (a.get(k) instanceof PDFRef) visitAnnot(a.get(k), depth + 1);
  };
  for (const p of pages) {
    const annots = doc.resolve(p.get('Annots'));
    if (Array.isArray(annots)) for (const r of annots) visitAnnot(r, 0);
  }
  if (commented || authors.length) {
    const names = uniq(authors);
    warnings.push({
      type: 'annotation-authors',
      message: commented
        ? `${commented} comment${commented === 1 ? '' : 's'} or markup${commented === 1 ? '' : 's'} in this PDF${names.length ? ' name their authors' : ''}${listDates(dates)}; metaset changes them only when asked to.`
        : `Popup notes in this PDF name their authors${listDates(dates)}; metaset changes them only when asked to.`,
      names,
      count: commented,
      dates: uniq(dates).sort(),
    });
  }

  // ---- embedded files: the EmbeddedFiles name tree, then file attachment annotations
  const names = doc.resolve(catalog.get('Names'));
  const embedded = [];
  if (names instanceof PDFDict) {
    for (const [key, fs] of nameTree(doc, names.get('EmbeddedFiles'))) {
      const f = fileSpec(doc, fs, key);
      if (f) embedded.push(f);
    }
  }
  const files = [...embedded, ...attached];
  if (files.length) {
    warnings.push({
      type: 'embedded-files',
      message: `Attached files carry their own names, dates and metadata${listDates(files.flatMap((f) => [f.created, f.modified]))}; metaset keeps them unless asked to remove them.`,
      names: uniq(files.map((f) => f.name)),
      count: files.length,
      files,
    });
  }

  // ---- filled form fields
  const nFields = countFilledFields(doc, catalog);
  if (nFields) {
    warnings.push({
      type: 'form-fields',
      message: `${nFields} form field${nFields === 1 ? ' is' : 's are'} filled in; metaset does not change form values.`,
      names: [],
      count: nFields,
    });
  }

  // ---- document JavaScript
  const nScripts = countScripts(doc, catalog);
  if (nScripts) {
    warnings.push({
      type: 'javascript',
      message: `The document has ${nScripts === 1 ? 'a script' : `${nScripts} scripts`} (JavaScript); metaset keeps them unless asked to remove them.`,
      names: [],
      count: nScripts,
    });
  }

  // ---- app private data on pages (dropped on save)
  const nPiece = pages.filter((p) => p.has('PieceInfo') || p.has('LastModified')).length;
  if (nPiece) {
    warnings.push({
      type: 'page-app-data',
      message: `${nPiece} page${nPiece === 1 ? ' has' : 's have'} app private data (/PieceInfo or /LastModified); metaset leaves it out of the new copy.`,
      names: [],
      count: nPiece,
      dropped: true,
    });
  }

  // ---- XMP on images (dropped on save)
  const images = imageFindings(doc, pages);
  const nImg = images.xmp;
  if (nImg) {
    warnings.push({
      type: 'image-xmp',
      message: `${nImg === 1 ? '1 image has its' : `${nImg} images have their`} own XMP metadata; metaset leaves it out of the new copy.`,
      names: [],
      count: nImg,
      dropped: true,
    });
  }

  // ---- EXIF, XMP, Photoshop data and comments inside JPEG images (dropped on save)
  const nCam = images.camera;
  if (nCam) {
    warnings.push({
      type: 'image-camera-data',
      message: `${nCam === 1 ? '1 image carries' : `${nCam} images carry`} camera or editing data inside the picture (${images.kinds.join(', ')}); metaset leaves it out of the new copy.`,
      names: [],
      count: nCam,
      kinds: images.kinds,
      dropped: true,
    });
  }

  // ---- an included figure's own Info, copied by pdfTeX or LuaTeX (dropped on save)
  const nFig = images.figures;
  if (nFig) {
    warnings.push({
      type: 'figure-info',
      message: `${nFig === 1 ? '1 figure keeps' : `${nFig} figures keep`} the Info and file name of the PDF ${nFig === 1 ? 'it was' : 'they were'} made from (/PTEX.InfoDict, /PTEX.FileName); metaset leaves them out of the new copy.`,
      names: images.figureNames,
      count: nFig,
      files: images.figureFiles,
      dropped: true,
    });
  }
  return warnings;
}
