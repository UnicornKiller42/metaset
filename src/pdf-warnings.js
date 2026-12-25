// Things in a PDF that can name people or tell its history, outside the
// Info dictionary and the XMP packet: comment authors, attachments, filled
// form fields, JavaScript, app private data on pages, the app named on
// layers, XMP on images, camera data (EXIF and the like) inside JPEG
// images, and the Info that pdfTeX and LuaTeX copy from an included PDF
// figure (/PTEX.InfoDict, /PTEX.FileName), and the details article threads
// keep (/I), and Acrobat's Web Capture data (the web addresses a PDF was
// captured from). Read only: this module reports them. The writer leaves
// out /PieceInfo, /LastModified, a layer's /CreatorInfo, the Web Capture
// data, nested XMP, the camera data, the figure Info and all of a thread's
// /I but its title, and on request (opt-in options of writeMetadata)
// changes comment authors or removes attachments and scripts.
//
//   pdfWarnings(doc) -> [{ type, message, names, count, ...extra }]
//
// The shape follows readOfficeMetadata().warnings so the UI can render both.

import { Lexer, PDFDict, PDFName, PDFRef, PDFStream, PDFString, bytesToBinary, parseValue } from './objects.js';
import { decodeText, parsePdfDate, partsToIso } from './text.js';
import { imageCodec, imageDataMetadata, jpegEnd, stripImageData } from './image-meta.js';
import { isLimitError } from './document.js';
import { isHfsPath, isLocalTarget, removeAllDoes, pointsTo, shortKind, showTarget } from './local-paths.js';

const MAX_DEPTH = 64;
const MAX_NODES = 100000;

// Annotation subtypes that are markup annotations (ISO 32000-1, 12.5.6.2):
// they can carry /T (the author), /M, /Popup and /IRT (in reply to).
export const MARKUP = new Set([
  'Text', 'FreeText', 'Line', 'Square', 'Circle', 'Polygon', 'PolyLine', 'Highlight', 'Underline', 'Squiggly',
  'StrikeOut', 'Stamp', 'Caret', 'Ink', 'FileAttachment', 'Sound', 'Redact', 'Projection',
]);

// The picture file inside an image stream: { codec ('jpeg' or 'jpx'), data,
// wrapped, parms }. Also when ASCII85, ASCIIHex or Flate wraps the picture
// before its own filter (ReportLab writes JPEGs as [/ASCII85Decode
// /DCTDecode]): data is then unwrapped, wrapped is true, and parms is the
// picture filter's own /DecodeParms as written (undefined for none). A
// /DecodeParms that is one dictionary, not an array, applies to every
// filter, as in pdf.js. null for any other stream, or one that won't decode.
const WRAPPERS = new Set(['ASCII85Decode', 'A85', 'ASCIIHexDecode', 'AHx', 'FlateDecode', 'Fl']);
export function imagePayload(doc, s) {
  const f = doc.resolve(s.dict.get('Filter'));
  const list = (Array.isArray(f) ? f : [f]).map((x) => doc.resolve(x));
  const codec = imageCodec(list.at(-1));
  if (!codec) return null;
  if (list.length === 1) return { codec, data: s.data, wrapped: false };
  if (!list.slice(0, -1).every((x) => x instanceof PDFName && WRAPPERS.has(x.name))) return null;
  const raw = s.dict.get('DecodeParms') ?? s.dict.get('DP');
  const parms = doc.resolve(raw);
  const outer = new PDFDict(new Map([['Filter', list.slice(0, -1)]]));
  let own;
  if (Array.isArray(parms)) {
    outer.set('DecodeParms', parms.slice(0, -1));
    own = parms.at(-1) ?? undefined;
  } else if (parms instanceof PDFDict) {
    outer.set('DecodeParms', parms);
    own = raw;
  }
  try {
    return { codec, data: doc.decodeStream(new PDFStream(outer, s.data)), wrapped: true, parms: own };
  } catch (err) {
    if (isLimitError(err)) throw err;
    return null;
  }
}

// JPEG pictures inline in a content stream (BI, the image's dictionary, ID,
// the data, EI). ReportLab's drawInlineImage puts a JPEG file there as it
// is, EXIF and all: BI /W 1 /H 1 /BPC 8 /CS /DeviceRGB /F [/A85 /DCT] ID.
// cleanInline(doc, content) -> { found: [{ kinds, left }], out, unchecked }: found
// has an entry for each such picture with metadata (kinds), and what
// cleaning leaves of it (left); out is the content with those pictures
// cleaned, each written again under the filters it had (/DCT alone, or
// under /A85 or /AHx), or null when nothing changes; unchecked is true
// when the walk stopped before inline images it didn't look at. Everything else stays
// byte for byte. An unfiltered image's data is as long as its size says,
// ceil(W * BPC * colours / 8) * H, when white space and EI follow and no EI
// before them could be taken for the end. The walk stops at an inline image
// whose data it can't measure (another filter and no /L): what follows
// could be read wrongly. Then the list's unchecked is true when another BI
// follows, so a note can say those images were not checked.
// ASCII85 data ends at its first ~, and readers allow white space before
// the > after it: ReportLab writes ~ and > on two lines when its lines of
// 60 break between them. ASCIIHex data ends at its first >.
const INLINE_FILTERS = { A85: 'A85', ASCII85Decode: 'A85', AHx: 'AHx', ASCIIHexDecode: 'AHx', DCT: 'DCT', DCTDecode: 'DCT' };
const isWhite = (c) => c === 0 || c === 9 || c === 10 || c === 12 || c === 13 || c === 32;
const ENDS_EI = new Set([...'()<>[]{}/%'].map((c) => c.charCodeAt(0)));
const hasBI = (d) => {
  for (let i = d.indexOf(0x42); i >= 0; i = d.indexOf(0x42, i + 1)) if (d[i + 1] === 0x49) return true;
  return false;
};
// BI as a word somewhere from `from` on.
const isEdge = (c) => c === undefined || isWhite(c) || ENDS_EI.has(c);
function moreBI(d, from) {
  for (let i = d.indexOf(0x42, from); i >= 0; i = d.indexOf(0x42, i + 1)) {
    if (d[i + 1] === 0x49 && (i === 0 || isEdge(d[i - 1])) && isEdge(d[i + 2])) return true;
  }
  return false;
}
// The data length of an unfiltered inline image, or -1 when its size or
// colour space (one named in the resources, say) doesn't give it.
const COLOURS = { G: 1, DeviceGray: 1, RGB: 3, DeviceRGB: 3, CMYK: 4, DeviceCMYK: 4 };
function rawLength(dict) {
  const get = (a, b) => dict.get(a) ?? dict.get(b);
  const w = get('W', 'Width');
  const h = get('H', 'Height');
  const mask = get('IM', 'ImageMask') === true;
  const bpc = get('BPC', 'BitsPerComponent') ?? (mask ? 1 : undefined);
  const cs = get('CS', 'ColorSpace');
  let colours = 1;
  if (!mask) {
    if (cs instanceof PDFName) colours = COLOURS[cs.name];
    else if (Array.isArray(cs) && cs[0] instanceof PDFName && (cs[0].name === 'I' || cs[0].name === 'Indexed')) colours = 1;
    else return -1;
  }
  if (!colours || !Number.isInteger(w) || !Number.isInteger(h) || w < 1 || h < 1 || ![1, 2, 4, 8, 16].includes(bpc) || (mask && bpc !== 1)) return -1;
  return Math.ceil((w * bpc * colours) / 8) * h;
}
function inlineJpegs(content) {
  const out = [];
  out.unchecked = false;
  if (!hasBI(content)) return out;
  const lx = new Lexer(content);
  let from = 0;
  const stop = () => {
    out.unchecked = moreBI(content, from);
    return out;
  };
  for (;;) {
    const tk = lx.next();
    if (tk.t === 'eof') return out;
    if (tk.t !== 'kw' || tk.v !== 'BI') continue;
    from = lx.pos;
    const dict = new Map();
    for (;;) {
      const k = lx.next();
      if (k.t === 'kw' && k.v === 'ID') break;
      if (k.t !== 'name') return stop();
      try {
        dict.set(k.v, parseValue(lx));
      } catch {
        return stop();
      }
    }
    // One white-space character after ID, then the data. JPEG bytes as they
    // are may follow \r\n: readers take the \n as data, and pdf.js's DCT
    // decoder skips to the JPEG's start (FF D8), so here the JPEG starts there.
    if (!isWhite(content[lx.pos])) return stop();
    let start = lx.pos + 1;
    const f = dict.get('F') ?? dict.get('Filter');
    const filters = (Array.isArray(f) ? f : f == null ? [] : [f]).map((x) => (x instanceof PDFName ? INLINE_FILTERS[x.name] ?? x.name : null));
    if (filters.length === 1 && filters[0] === 'DCT' && content[lx.pos] === 13 && content[start] === 10 && content[start + 1] === 0xff && content[start + 2] === 0xd8) start++;
    const length = dict.get('L') ?? dict.get('Length');
    let end = -1;
    let mark = -1;
    if (filters[0] === 'A85') {
      mark = content.indexOf(0x7e, start);
      let e = mark + 1;
      while (mark >= 0 && e < content.length && isWhite(content[e])) e++;
      if (mark < 0 || content[e] !== 0x3e) return stop();
      end = e + 1;
    } else if (filters[0] === 'AHx') {
      mark = content.indexOf(0x3e, start);
      end = mark < 0 ? -1 : mark + 1;
    } else if (typeof length === 'number') end = start + length;
    else if (filters.length === 1 && filters[0] === 'DCT') {
      const e = jpegEnd(content.subarray(start));
      end = e < 0 ? -1 : start + e;
    } else if (!filters.length) {
      const n = rawLength(dict);
      end = n < 0 || !isWhite(content[start + n]) ? -1 : start + n;
    }
    if (end < start || end > content.length) return stop();
    // EI, after any white space, then white space, a delimiter or the end.
    let p = end;
    while (p < content.length && isWhite(content[p])) p++;
    if (content[p] !== 0x45 || content[p + 1] !== 0x49 || !isEdge(content[p + 2])) return stop();
    // A length worked out from the size: no EI before that one may end in
    // white space or a delimiter, as a reader that looks for EI would stop there.
    if (!filters.length && typeof length !== 'number') {
      for (let q = content.indexOf(0x45, start); q >= 0 && q < p; q = content.indexOf(0x45, q + 1)) {
        if (content[q + 1] === 0x49 && isEdge(content[q + 2])) return stop();
      }
    }
    lx.pos = p + 2;
    if (filters.at(-1) === 'DCT' && filters.slice(0, -1).every((x) => x === 'A85' || x === 'AHx') && typeof length !== 'number') out.push({ start, end, mark, filters });
  }
}

function encodeA85(b) {
  let s = '';
  for (let i = 0; i < b.length; i += 4) {
    const k = Math.min(4, b.length - i);
    let n = 0;
    for (let j = 0; j < 4; j++) n = n * 256 + (j < k ? b[i + j] : 0);
    if (n === 0 && k === 4) {
      s += 'z';
      continue;
    }
    const d = [];
    for (let j = 0; j < 5; j++) {
      d.unshift(String.fromCharCode(33 + (n % 85)));
      n = Math.floor(n / 85);
    }
    s += d.join('').slice(0, k + 1);
  }
  return `${s}~>`;
}
const encodeAHx = (b) => `${Array.from(b, (x) => x.toString(16).padStart(2, '0')).join('')}>`;
const latinBytes = (s) => Uint8Array.from(s, (c) => c.charCodeAt(0));

// Where the first filter's decoder stops reading: ASCII85 at its first ~,
// ASCIIHex at its first >.
const decoderStop = (content, x) => (x.filters[0] === 'A85' ? content.indexOf(0x7e, x.start) : x.filters[0] === 'AHx' ? content.indexOf(0x3e, x.start) : -1);

export function cleanInline(doc, content) {
  const found = [];
  const pieces = [];
  const images = inlineJpegs(content);
  const { unchecked } = images;
  let at = 0;
  for (const x of images) {
    const wrap = x.filters.slice(0, -1);
    // The decoder and the walk must agree on where the data ends, or the
    // copy would lose or repeat what lies between: then nothing changes.
    if (wrap.length && decoderStop(content, x) !== x.mark) return { found, out: null, unchecked };
    let jpeg;
    try {
      jpeg = wrap.length
        ? doc.decodeStream(new PDFStream(new PDFDict(new Map([['Filter', wrap.map((n) => new PDFName(n))]])), content.subarray(x.start, x.end)))
        : content.subarray(x.start, x.end);
    } catch (err) {
      if (isLimitError(err)) throw err;
      continue;
    }
    const kinds = imageDataMetadata('jpeg', jpeg);
    if (!kinds.length) continue;
    const clean = stripImageData('jpeg', jpeg);
    found.push({ kinds, left: clean ? imageDataMetadata('jpeg', clean) : kinds });
    if (!clean) continue;
    let data = clean;
    for (const n of [...wrap].reverse()) data = latinBytes(n === 'A85' ? encodeA85(data) : encodeAHx(data));
    pieces.push(content.subarray(at, x.start), data);
    at = x.end;
  }
  if (!pieces.length) return { found, out: null, unchecked };
  pieces.push(content.subarray(at));
  const out = new Uint8Array(pieces.reduce((n, b) => n + b.length, 0));
  let o = 0;
  for (const b of pieces) {
    out.set(b, o);
    o += b.length;
  }
  return { found, out: sameAround(content, images, out) ? out : null, unchecked };
}

// The new content, walked again, must hold the same inline images, with
// the same bytes before, between and after them (the EI included) as the
// original.
const sameBytes = (a, b) => a.length === b.length && a.every((c, i) => c === b[i]);
function sameAround(content, images, out) {
  const again = inlineJpegs(out);
  if (again.length !== images.length) return false;
  for (let i = 0; i <= images.length; i++) {
    const gap = (list, d) => d.subarray(i ? list[i - 1].end : 0, i < list.length ? list[i].start : d.length);
    if (!sameBytes(gap(images, content), gap(again, out))) return false;
  }
  return true;
}

const uniq = (a) => [...new Set(a.filter((x) => x != null && x !== ''))];

// ---- links to files on the author's computer
// Word, PowerPoint and other apps that save as PDF turn a link to a file on
// the computer into a URI action (file:///C:/...) or a Launch or GoToR
// action with a file specification. PDF writes an absolute path in a file
// specification as /C/folder/file: a drive letter between slashes.
export const PATH_ACTIONS = new Set(['Launch', 'GoToR', 'ImportData']);
export const FILESPEC_KEYS = ['UF', 'F', 'DOS', 'Mac', 'Unix'];
export const isLocalPdfPath = (t) => isLocalTarget(t) || /^\/[A-Za-z]\//.test(t);
// A Launch action's Windows folder or argument without the double quotes a
// command line puts around a path with a space in it.
export const unquote = (t) => /^"(.*)"$/s.exec(t)?.[1] ?? t;
// A Launch action's Windows file to open (/P) is a command line too: one
// path, or arguments with paths among them, in double quotes
// (/s "C:\Users\jdoe\run.txt") or not (/s C:\Users\jdoe\run.txt).
// QUOTED_ARG finds each quoted part. Inside quotes a backslash escapes a
// quote (-m "say \"hi\""), except one that ends the argument, as after a
// folder ("C:\Temp\" -q).
export const QUOTED_ARG = /"((?:[^"\\]|\\"(?!\s|$)|\\)*)"/g;
// A quoted part, or a word outside quotes.
const WIN_ARG = new RegExp(`${QUOTED_ARG.source}|([^\\s"]+)`, 'g');
// The local paths in /P, each with where it is (index, length of the text
// it takes) and whether it is quoted. The whole text is one path when
// nothing in it is quoted and it is a local path starting with one (or a
// classic Mac path, whose volume name can have a space), as
// C:\Users\jdoe\My Notes\todo.txt; else each quoted part that is a local
// path, and each word outside quotes that is one: a path with a space needs
// quotes on a Windows command line.
export function winArgParts(t) {
  const args = [...t.matchAll(WIN_ARG)];
  const words = args.filter((m) => m[2] != null).map((m) => m[2]);
  const local = (p) => p && isLocalPdfPath(p);
  if (words.length === args.length && local(t) && (local(words[0]) || isHfsPath(t) || !words.some(local))) {
    return [{ index: 0, length: t.length, path: t, quoted: false }];
  }
  return args.filter((m) => local(m[1] ?? m[2]))
    .map((m) => ({ index: m.index, length: m[0].length, path: m[1] ?? m[2], quoted: m[1] != null }));
}
export const winArgPaths = (t) => winArgParts(t).map((a) => a.path);
// /P with each local path in it put through short, in its quotes if any.
export function shortWinArgs(t, short) {
  let out = '';
  let at = 0;
  for (const a of winArgParts(t)) {
    out += t.slice(at, a.index) + (a.quoted ? `"${short(a.path)}"` : short(a.path));
    at = a.index + a.length;
  }
  return out + t.slice(at);
}

// The local paths an action names, as text: [] when none.
export const actionPaths = (doc, a) => actionTargets(doc, a).map((x) => x.path);

// The same, each as { path, kind }: kind is what "Remove everything" makes
// of it (shortKind's 'file', 'folder' or 'dot'), or 'start' for the folder
// a Launch action starts its program in (/Win /D), which it leaves out.
// The program (/Win /F) is a file whatever it is called: file: true.
export function actionTargets(doc, a) {
  a = doc.resolve(a);
  if (!(a instanceof PDFDict)) return [];
  const s = a.nameOf('S');
  const text = (v) => {
    v = doc.resolve(v);
    return v instanceof PDFString ? decodeText(v.bytes).replace(/\0+$/, '').trim() : '';
  };
  if (s === 'URI') {
    const t = text(a.get('URI'));
    return t && isLocalTarget(t) ? [{ path: t, kind: shortKind(t) }] : [];
  }
  if (!PATH_ACTIONS.has(s)) return [];
  const out = [];
  const spec = (v) => {
    const d = doc.resolve(v);
    if (d instanceof PDFString) out.push(text(d));
    else if (d instanceof PDFDict) for (const k of FILESPEC_KEYS) out.push(text(d.get(k)));
  };
  spec(a.get('F'));
  const win = doc.resolve(a.get('Win'));
  // Its Windows parameters: the program (/F), the folder to start in (/D)
  // and the file to open (/P), the last two quoted when they hold a space,
  // /P maybe with arguments.
  // The program is a file, whatever its name looks like.
  const start = win instanceof PDFDict ? unquote(text(win.get('D'))) : '';
  const program = win instanceof PDFDict ? out.length : -1;
  if (win instanceof PDFDict) out.push(text(win.get('F')), ...winArgPaths(text(win.get('P'))));
  const local = (t) => t && isLocalPdfPath(t);
  return [
    ...out.map((t, i) => local(t) && (i === program ? { path: t, kind: shortKind(t, false, true), file: true } : { path: t, kind: shortKind(t, false) })).filter(Boolean),
    ...(local(start) ? [{ path: start, kind: 'start' }] : []),
  ];
}

// The local path a file specification's description (/Desc) holds, as
// text, or '': some apps put the path of the file there.
export function descPath(doc, fs) {
  const d = doc.resolve(fs);
  const v = d instanceof PDFDict ? doc.resolve(d.get('Desc')) : null;
  const t = v instanceof PDFString ? decodeText(v.bytes).replace(/\0+$/, '').trim() : '';
  return t && isLocalPdfPath(t) ? t : '';
}

// The local paths an attached file's names (/UF, /F, /DOS, /Mac, /Unix)
// hold, as text: [] when none. Some apps name the file by the whole path
// it had on the author's computer.
export function attachmentNamePaths(doc, fs) {
  const d = doc.resolve(fs);
  if (!(d instanceof PDFDict)) return [];
  return uniq(FILESPEC_KEYS.map((k) => {
    const v = doc.resolve(d.get(k));
    return v instanceof PDFString ? decodeText(v.bytes).replace(/\0+$/, '').trim() : '';
  })).filter((t) => isLocalPdfPath(t));
}

// Local paths in the actions of links and other annotations (/A, /AA), of
// bookmarks, of pages (/AA) and of the document (/OpenAction, /AA), with
// the /Next actions they chain to, each action once, in the descriptions
// of the file specifications of actions, attached files and file
// attachment annotations, and in the names of attached files (with their
// keys in the EmbeddedFiles name tree), each file specification once:
// { count: the actions, descriptions and attached files so named,
// descriptions, attachmentNames, paths, shortTo: what "Remove everything"
// makes of them (shortKind's; an attached file's name and a description
// name a file), pointTo: what the actions point to ('file'
// when one of an action's paths is a file, else 'folder'), starts: the
// actions whose /Win /D names a local folder, which goes, bases: 1 when
// the catalog's /URI /Base (the base URL of the links) is a local folder,
// which goes too }.
function localFileLinks(doc, catalog, pages) {
  const paths = [];
  const shortTo = new Set();
  const pointTo = new Set();
  let starts = 0;
  let count = 0;
  let descriptions = 0;
  let attachmentNames = 0;
  let budget = MAX_NODES;
  const seen = new Set();
  // attached: the file specification of an attached file, whose names
  // count here (an action's file names count with the action). treeKey:
  // its key in the EmbeddedFiles name tree, which names it too, often by
  // the same path: a file named by a path counts once, however many of
  // its names hold one (named: the file specifications counted so).
  const named = new Set();
  const name = (key, found) => {
    if (!found.length) return;
    if (!named.has(key)) attachmentNames++;
    named.add(key);
    paths.push(...found);
    for (const t of found) shortTo.add(shortKind(t, false, true));
  };
  const spec = (v, attached = false, treeKey = '') => {
    if (v == null) return;
    const key = v instanceof PDFRef ? v.key : doc.resolve(v);
    const keyPath = treeKey && isLocalPdfPath(treeKey) ? [treeKey] : [];
    if (seen.has(key)) {
      name(key, keyPath);
      return;
    }
    if (--budget < 0) return;
    seen.add(key);
    name(key, attached ? [...attachmentNamePaths(doc, v), ...keyPath] : []);
    const t = descPath(doc, v);
    if (!t) return;
    descriptions++;
    paths.push(t);
    shortTo.add(shortKind(t, false, true));
  };
  const action = (v, depth = 0) => {
    if (v == null || depth > MAX_DEPTH) return;
    const key = v instanceof PDFRef ? v.key : doc.resolve(v);
    if (seen.has(key) || --budget < 0) return;
    seen.add(key);
    const found = actionTargets(doc, v);
    if (found.length) {
      count++;
      pointTo.add(found.some((x) => x.kind === 'file' || x.file) ? 'file' : 'folder');
      if (found.some((x) => x.kind === 'start')) starts++;
    }
    for (const x of found) {
      paths.push(x.path);
      if (x.kind !== 'start') shortTo.add(x.kind);
    }
    const a = doc.resolve(v);
    if (!(a instanceof PDFDict)) return;
    if (PATH_ACTIONS.has(a.nameOf('S'))) spec(a.get('F'));
    const next = doc.resolve(a.get('Next'));
    if (Array.isArray(next)) for (const x of next) action(x, depth + 1);
    else if (next) action(a.get('Next'), depth + 1);
  };
  const more = (d) => {
    const aa = doc.resolve(d.get('AA'));
    if (aa instanceof PDFDict) for (const k of aa.keys()) action(aa.get(k));
  };
  action(catalog.get('OpenAction'));
  more(catalog);
  for (const p of pages) {
    if (budget < 0) break;
    more(p);
    const annots = doc.resolve(p.get('Annots'));
    if (!Array.isArray(annots)) continue;
    for (const r of annots) {
      const a = doc.resolve(r);
      if (!(a instanceof PDFDict)) continue;
      action(a.get('A'));
      more(a);
      if (a.nameOf('Subtype') === 'FileAttachment') spec(a.get('FS'), true);
    }
  }
  const names = doc.resolve(catalog.get('Names'));
  if (names instanceof PDFDict) for (const [key, fs] of nameTree(doc, names.get('EmbeddedFiles'))) spec(fs, true, key);
  const outlines = doc.resolve(catalog.get('Outlines'));
  const items = outlines instanceof PDFDict ? [outlines.get('First')] : [];
  const done = new Set();
  while (items.length && budget >= 0) {
    const r = items.pop();
    const key = r instanceof PDFRef ? r.key : doc.resolve(r);
    if (r == null || done.has(key) || --budget < 0) continue;
    done.add(key);
    const item = doc.resolve(r);
    if (!(item instanceof PDFDict)) continue;
    action(item.get('A'));
    items.push(item.get('Next'), item.get('First'));
  }
  const uri = doc.resolve(catalog.get('URI'));
  // Only a string: a name here is no URL, pdf.js ignores it, and the writer
  // leaves it, so it is not reported either.
  const base = uri instanceof PDFDict && doc.resolve(uri.get('Base')) instanceof PDFString ? textOf(doc, uri.get('Base')) : '';
  const bases = base && isLocalTarget(base) ? 1 : 0;
  if (bases) paths.push(base);
  return {
    count: count + descriptions + attachmentNames + bases, descriptions, attachmentNames, bases, paths, shortTo: [...shortTo].sort(), pointTo: [...pointTo].sort(), starts,
  };
}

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

// Acrobat Web Capture data: /SpiderInfo in the catalog (the capture
// commands, each with its /URL) and the /IDS and /URLS name trees (content
// sets, with the address each page came from, /AU, and when, /TS).
// null when there is none, else { urls, dates }.
function webCaptureFindings(doc, catalog) {
  const spider = doc.resolve(catalog.get('SpiderInfo'));
  const names = doc.resolve(catalog.get('Names'));
  const trees = names instanceof PDFDict ? ['IDS', 'URLS'].filter((k) => names.has(k)) : [];
  if (!(spider instanceof PDFDict) && !trees.length) return null;
  const urls = [];
  const dates = [];
  const list = (v) => {
    v = doc.resolve(v);
    return (Array.isArray(v) ? v.slice(0, MAX_NODES) : [v]).map((x) => doc.resolve(x)).filter((x) => x instanceof PDFDict);
  };
  const command = (c) => urls.push(textOf(doc, c.get('URL')));
  if (spider instanceof PDFDict) list(spider.get('C')).forEach(command);
  for (const tree of trees) {
    for (const [key, value] of nameTree(doc, names.get(tree))) {
      if (tree === 'URLS') urls.push(key);
      for (const set of list(value)) {
        dates.push(dateOf(doc, set.get('TS')));
        for (const si of list(set.get('SI'))) {
          const au = doc.resolve(si.get('AU'));
          urls.push(au instanceof PDFDict ? textOf(doc, au.get('U')) : textOf(doc, au));
          dates.push(dateOf(doc, si.get('TS')));
          for (const c of list(si.get('C'))) command(c);
        }
      }
    }
  }
  return { urls: uniq(urls), dates: uniq(dates).sort() };
}

// The XMP packet of an XFA form (/AcroForm /XFA). Designer and LiveCycle
// write the form's XML as packets, often as an array of names and streams
// ([(preamble) s (template) s (xmpmeta) s ...]), one of them an
// <x:xmpmeta> copy of the document's XMP. A packet is known by its root
// element, not its name; an XML declaration, comments, other processing
// instructions and white space may come before it. { drop, kept, whole,
// unreadable }: drop, the indexes in the array of each xmpmeta packet's
// name and stream; kept, how many packets hold XMP that can't be taken
// out alone (XFA as one stream, whole, or XMP inside another packet);
// unreadable, how many packets couldn't be decoded, copied as they are.
// null when the form has none of these.
const XFA_XMP_ROOT = /^(?:\xef\xbb\xbf)?(?:\s|<\?(?:[^?]|\?(?!>))*\?>|<!--(?:[^-]|-(?!->))*-->)*<(?:[\w.-]+:)?xmpmeta[\s>/]/;
const XFA_XMP_ANY = /<(?:[\w.-]+:)?xmpmeta[\s>/]/;
export function xfaXmp(doc, catalog) {
  const form = doc.resolve(catalog.get('AcroForm'));
  const xfa = form instanceof PDFDict ? doc.resolve(form.get('XFA')) : null;
  let unreadable = 0;
  const text = (v) => {
    const s = doc.resolve(v);
    if (!(s instanceof PDFStream)) return '';
    try {
      return bytesToBinary(doc.decodeStream(s));
    } catch {
      unreadable++; // unreadable or too large: copied as it is
      return '';
    }
  };
  const drop = new Set();
  let kept = 0;
  const whole = !Array.isArray(xfa);
  if (!whole) {
    for (let i = 0; i + 1 < xfa.length && i < MAX_NODES; i += 2) {
      const t = text(xfa[i + 1]);
      if (XFA_XMP_ROOT.test(t)) drop.add(i).add(i + 1);
      else if (XFA_XMP_ANY.test(t)) kept++;
    }
  } else if (XFA_XMP_ANY.test(text(xfa))) kept++;
  return drop.size || kept || unreadable ? { drop, kept, whole, unreadable } : null;
}

// Every page dictionary, in order, with a guard against loops.
export function pageDicts(doc, catalog) {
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

// The document's own scripts: the JavaScript name tree, and the open action
// and document actions (/AA) with the /Next actions they chain to, each
// action once.
function countScripts(doc, catalog) {
  let n = 0;
  const names = doc.resolve(catalog.get('Names'));
  if (names instanceof PDFDict) n += nameTree(doc, names.get('JavaScript')).length;
  const seen = new Set();
  const action = (v, depth) => {
    const key = v instanceof PDFRef ? v.key : doc.resolve(v);
    if (depth > MAX_DEPTH || seen.has(key) || seen.size > MAX_NODES) return;
    seen.add(key);
    const a = doc.resolve(v);
    if (!(a instanceof PDFDict)) return;
    if (isScriptAction(doc, a)) n++;
    const next = doc.resolve(a.get('Next'));
    if (Array.isArray(next)) for (const x of next) action(x, depth + 1);
    else if (next) action(a.get('Next'), depth + 1);
  };
  action(catalog.get('OpenAction'), 0);
  const aa = doc.resolve(catalog.get('AA'));
  if (aa instanceof PDFDict) for (const k of aa.keys()) action(aa.get(k), 0);
  return n;
}

// Scripts outside the catalog: bookmark actions (/A), link and other
// annotation actions (/A, /AA), form field actions (/AA) and page actions
// (/AA), with the /Next actions they chain to. Each bookmark, annotation,
// field and action is counted once (a field and its widget are often one
// dictionary), and the walk stops after MAX_NODES of them so a huge file
// stays quick. -> { n, bookmarks }: all of them, and those in bookmarks.
function countOtherScripts(doc, catalog, pages) {
  let n = 0;
  let budget = MAX_NODES;
  const seen = new Set();
  const once = (v) => {
    const key = v instanceof PDFRef ? v.key : doc.resolve(v);
    if (seen.has(key) || --budget < 0) return false;
    seen.add(key);
    return true;
  };
  const action = (v, depth) => {
    if (depth > MAX_DEPTH || !once(v)) return;
    const a = doc.resolve(v);
    if (!(a instanceof PDFDict)) return;
    if (a.nameOf('S') === 'JavaScript') n++;
    const next = doc.resolve(a.get('Next'));
    if (Array.isArray(next)) for (const x of next) action(x, depth + 1);
    else if (next) action(a.get('Next'), depth + 1);
  };
  const actions = (d) => {
    if (d.has('A')) action(d.get('A'), 0);
    const aa = doc.resolve(d.get('AA'));
    if (aa instanceof PDFDict) for (const k of aa.keys()) action(aa.get(k), 0);
  };
  for (const p of pages) {
    if (budget < 0) break;
    actions(p);
    const annots = doc.resolve(p.get('Annots'));
    if (!Array.isArray(annots)) continue;
    for (const r of annots) {
      if (!once(r)) continue;
      const a = doc.resolve(r);
      if (a instanceof PDFDict) actions(a);
    }
  }
  const form = doc.resolve(catalog.get('AcroForm'));
  const visit = (fields, depth) => {
    if (!Array.isArray(fields) || depth > MAX_DEPTH) return;
    for (const r of fields) {
      if (!once(r)) continue;
      const f = doc.resolve(r);
      if (!(f instanceof PDFDict)) continue;
      actions(f);
      visit(doc.resolve(f.get('Kids')), depth + 1);
    }
  };
  if (form instanceof PDFDict) visit(doc.resolve(form.get('Fields')), 0);
  // Bookmarks: each item's children (/First) and the items after it (/Next).
  const beforeMarks = n;
  const outlines = doc.resolve(catalog.get('Outlines'));
  const items = outlines instanceof PDFDict ? [outlines.get('First')] : [];
  while (items.length && budget >= 0) {
    const r = items.pop();
    if (r == null || !once(r)) continue;
    const item = doc.resolve(r);
    if (!(item instanceof PDFDict)) continue;
    if (item.has('A')) action(item.get('A'), 0);
    items.push(item.get('Next'), item.get('First'));
  }
  return { n, bookmarks: n - beforeMarks };
}

// Images (and form drawings' images, and page thumbnails), counted once each:
// { xmp: with their own XMP packet, formXmp: form drawings (often a PDF or
// Illustrator file placed in InDesign) with their own XMP packet, camera:
// with metadata inside the image
// data, kinds: what that is ('EXIF', 'XMP', 'Photoshop', 'comment'...),
// kept and keptKinds: the same for images whose metadata a save can't take out,
// figures: forms with pdfTeX's /PTEX.* keys, figureNames: the authors in
// their /PTEX.InfoDict, figureFiles: their /PTEX.FileName, fontXmp: fonts
// with an XMP packet on the font, its descriptor or its font file,
// appearanceXmp: annotations with one on an appearance stream, unchecked:
// content streams whose inline images after an unreadable one were not
// looked at }. The
// resources of annotation appearances are walked as a page's are.
function imageFindings(doc, pages) {
  const found = new Set();
  const forms = new Set();
  const fonts = new Set();
  const appearances = new Set();
  const figures = new Set();
  const figureNames = [];
  const figureFiles = [];
  const camera = new Set();
  const unchecked = new Set();
  const kinds = new Set();
  const kept = new Set();
  const keptKinds = new Set();
  const seen = new Set();
  const inData = (s, id) => {
    const p = imagePayload(doc, s);
    const k = p ? imageDataMetadata(p.codec, p.data) : [];
    if (!k.length) return;
    // What cleaning leaves: a JPEG 2000 image keeps metadata that sits
    // inside another box, and all of it when it has a fragment table.
    // One that loses its top-level boxes and keeps deeper ones is in both.
    const out = stripImageData(p.codec, p.data);
    const left = out ? imageDataMetadata(p.codec, out) : k;
    if (left.length) {
      kept.add(id);
      for (const x of left) keptKinds.add(x);
      if (!out) return;
    }
    camera.add(id);
    for (const x of k) kinds.add(x);
  };
  // JPEG pictures inline in a content stream, each counted on its own.
  const inlineIn = (s, id) => {
    let data;
    try {
      data = doc.decodeStream(s);
    } catch {
      return; // unreadable or too large: copied as it is
    }
    const r = cleanInline(doc, data);
    if (r.unchecked) unchecked.add(id);
    r.found.forEach(({ kinds: k, left }, i) => {
      const key = `${id}#inline${i}`;
      if (left.length) {
        kept.add(key);
        for (const x of left) keptKinds.add(x);
        if (left.length === k.length) return;
      }
      camera.add(key);
      for (const x of k) kinds.add(x);
    });
  };
  const hasXmp = (d) => {
    d = doc.resolve(d);
    const m = d instanceof PDFStream ? d.dict.get('Metadata') : d instanceof PDFDict ? d.get('Metadata') : null;
    return doc.resolve(m) instanceof PDFStream;
  };
  // A font, its descriptor or its font file; a Type0 font's descendant too.
  const fontHasXmp = (f, depth = 0) => {
    f = doc.resolve(f);
    if (!(f instanceof PDFDict) || depth > 2) return false;
    if (hasXmp(f)) return true;
    const fd = doc.resolve(f.get('FontDescriptor'));
    if (fd instanceof PDFDict && (hasXmp(fd) || ['FontFile', 'FontFile2', 'FontFile3'].some((k) => hasXmp(fd.get(k))))) return true;
    const desc = doc.resolve(f.get('DescendantFonts'));
    return Array.isArray(desc) && desc.some((d) => fontHasXmp(d, depth + 1));
  };
  const visitResources = (res, depth) => {
    res = doc.resolve(res);
    if (!(res instanceof PDFDict) || depth > 16) return;
    const fontRes = doc.resolve(res.get('Font'));
    if (fontRes instanceof PDFDict) {
      for (const key of fontRes.keys()) {
        const ref = fontRes.get(key);
        const id = ref instanceof PDFRef ? ref.key : null;
        if (id && seen.has(id)) continue;
        if (id) seen.add(id);
        if (fontHasXmp(ref)) fonts.add(id ?? `${fonts.size}#direct`);
      }
    }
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
        if (doc.resolve(s.dict.get('Metadata')) instanceof PDFStream) forms.add(id ?? `${forms.size}#direct`);
        if (s.dict.keys().some((k) => k.startsWith('PTEX.'))) {
          figures.add(id ?? `${figures.size}#direct`);
          const info = doc.resolve(s.dict.get('PTEX.InfoDict'));
          if (info instanceof PDFDict) figureNames.push(textOf(doc, info.get('Author')));
          figureFiles.push(textOf(doc, s.dict.get('PTEX.FileName')));
        }
        inlineIn(s, id ?? `${camera.size}#direct`);
        visitResources(s.dict.get('Resources'), depth + 1);
      }
    }
  };
  // An annotation's appearance streams: /N, /R and /D, each a stream or a
  // dictionary of streams by state.
  const visitAppearances = (annot, id) => {
    const ap = doc.resolve(annot.get('AP'));
    if (!(ap instanceof PDFDict)) return;
    for (const k of ['N', 'R', 'D']) {
      const v = doc.resolve(ap.get(k));
      const streams = v instanceof PDFStream ? [ap.get(k)] : v instanceof PDFDict ? v.keys().map((s) => v.get(s)) : [];
      for (const ref of streams) {
        const sid = ref instanceof PDFRef ? ref.key : null;
        if (sid && seen.has(sid)) continue;
        if (sid) seen.add(sid);
        const st = doc.resolve(ref);
        if (!(st instanceof PDFStream)) continue;
        if (hasXmp(st)) appearances.add(id);
        if (st.dict.nameOf('Subtype') === 'Form') inlineIn(st, sid ?? `${id}#${k}`);
        visitResources(st.dict.get('Resources'), 1);
      }
    }
  };
  // A page without /Resources takes them from the page tree above it.
  const resourcesOf = (p) => {
    for (let d = p, i = 0; d instanceof PDFDict && i < MAX_DEPTH; d = doc.resolve(d.get('Parent')), i++) {
      if (d.has('Resources')) return d.get('Resources');
    }
    return null;
  };
  let budget = MAX_NODES;
  for (const [n, p] of pages.entries()) {
    const c = p.get('Contents');
    const list = doc.resolve(c);
    (Array.isArray(list) ? list : [c]).forEach((r, i) => {
      const sid = r instanceof PDFRef ? r.key : null;
      if (sid && seen.has(sid)) return;
      if (sid) seen.add(sid);
      const st = doc.resolve(r);
      if (st instanceof PDFStream) inlineIn(st, sid ?? `${n}#contents${i}`);
    });
    visitResources(resourcesOf(p), 0);
    const thumb = p.get('Thumb');
    const t = doc.resolve(thumb);
    if (t instanceof PDFStream) inData(t, thumb instanceof PDFRef ? thumb.key : `${camera.size}#thumb`);
    const annots = doc.resolve(p.get('Annots'));
    if (!Array.isArray(annots)) continue;
    for (const r of annots) {
      if (--budget < 0) break;
      const a = doc.resolve(r);
      if (a instanceof PDFDict) visitAppearances(a, r instanceof PDFRef ? r.key : `${budget}#annot`);
    }
  }
  return {
    xmp: found.size, formXmp: forms.size, camera: camera.size, kinds: [...kinds].sort(), kept: kept.size, keptKinds: [...keptKinds].sort(), figures: figures.size, figureNames: uniq(figureNames), figureFiles: uniq(figureFiles),
    fontXmp: fonts.size, appearanceXmp: appearances.size, unchecked: unchecked.size,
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
        ? `${names.length ? '' : 'This PDF has '}${commented === 1 ? '1 comment or markup' : `${commented} comments or markups`}${names.length ? ` in this PDF ${commented === 1 ? 'names its author' : 'name their authors'}` : ''}${listDates(dates)}; metaset changes ${commented === 1 ? 'it' : 'them'} only when asked to.`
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
    const one = files.length === 1;
    warnings.push({
      type: 'embedded-files',
      message: `${one ? '1 attached file carries its own name, dates and metadata' : `${files.length} attached files carry their own names, dates and metadata`}${listDates(files.flatMap((f) => [f.created, f.modified]))}; metaset keeps ${one ? 'it' : 'them'} unless asked to remove ${one ? 'it' : 'them'}.`,
      names: uniq(files.map((f) => f.name)),
      count: files.length,
      files,
    });
  }

  // ---- links to files on the author's computer
  const {
    count: n, descriptions, attachmentNames, bases, paths, shortTo, pointTo, starts,
  } = localFileLinks(doc, catalog, pages);
  if (n) {
    const targets = uniq(paths.map(showTarget)).sort();
    const links = n - descriptions - attachmentNames - bases;
    const what = [
      links && (links === 1 ? `1 link points to ${pointsTo(pointTo)}` : `${links} links point to ${pointsTo(pointTo, true)}`),
      descriptions && (descriptions === 1 ? '1 file description names a file' : `${descriptions} file descriptions name files`),
      attachmentNames && (attachmentNames === 1 ? '1 attached file is named by its path' : `${attachmentNames} attached files are named by their paths`),
      bases && `${n > bases ? 't' : 'T'}he base URL of the links points to a folder`,
    ].filter(Boolean).join(' and ');
    warnings.push({
      type: 'local-file-links',
      message: `${what} on the computer this was made on (${targets.slice(0, 3).join(', ')}${targets.length > 3 ? ', ...' : ''}); "Remove everything" ${removeAllDoes(n, shortTo, starts, undefined, bases)}.`,
      names: [],
      count: n,
      pictures: 0,
      descriptions,
      attachmentNames,
      targets,
      shortTo,
      pointTo,
      startFolders: starts,
      bases,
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

  // ---- JavaScript: the document's own, and in links, form fields and pages
  const nDocScripts = countScripts(doc, catalog);
  const { n: nOther, bookmarks } = countOtherScripts(doc, catalog, pages);
  const nScripts = nDocScripts + nOther;
  if (nScripts) {
    warnings.push({
      type: 'javascript',
      message: `The document has ${nScripts === 1 ? 'a script' : `${nScripts} scripts`} (JavaScript)${nOther ? `, ${nOther === nScripts ? '' : `${nOther} of them `}in ${bookmarks ? 'bookmarks, ' : ''}links, form fields or page actions` : ''}; metaset keeps them unless asked to remove them.`,
      names: [],
      count: nScripts,
      other: nOther,
      bookmarks,
    });
  }

  // ---- article threads with their own Info (dropped on save, but the title)
  const threadList = doc.resolve(catalog.get('Threads'));
  const threadNames = [];
  const threadDates = [];
  const threadKeys = new Set();
  let nThreads = 0;
  for (const t of Array.isArray(threadList) ? threadList.slice(0, MAX_NODES) : []) {
    const td = doc.resolve(t);
    const info = td instanceof PDFDict ? doc.resolve(td.get('I')) : null;
    if (!(info instanceof PDFDict) || !info.keys().some((k) => k !== 'Title')) continue;
    nThreads++;
    for (const k of info.keys()) if (k !== 'Title') threadKeys.add(k);
    threadNames.push(textOf(doc, info.get('Author')));
    threadDates.push(dateOf(doc, info.get('CreationDate')), dateOf(doc, info.get('ModDate')));
  }
  if (nThreads) {
    const names = uniq(threadNames);
    warnings.push({
      type: 'thread-info',
      message: `${nThreads === 1 ? '1 article thread has its' : `${nThreads} article threads have their`} own information dictionary (/I)${names.length ? ' with an author' : ''}${listDates(threadDates)}; metaset leaves it out of the new copy, all but the title.`,
      names,
      count: nThreads,
      dates: uniq(threadDates).sort(),
      keys: [...threadKeys].sort(),
      dropped: true,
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

  // ---- the app named on layers (/Usage /CreatorInfo, dropped on save)
  const ocProps = doc.resolve(catalog.get('OCProperties'));
  const ocgList = ocProps instanceof PDFDict ? doc.resolve(ocProps.get('OCGs')) : null;
  const layerApps = [];
  let nLayers = 0;
  // The people, job titles or organisations a layer is meant for (/Usage
  // /User /Name, one text or an array; kept unless Remove everything).
  const layerUsers = [];
  let nUserLayers = 0;
  for (const ref of Array.isArray(ocgList) ? ocgList.slice(0, MAX_NODES) : []) {
    const ocg = doc.resolve(ref);
    const usage = ocg instanceof PDFDict ? doc.resolve(ocg.get('Usage')) : null;
    const user = usage instanceof PDFDict ? doc.resolve(usage.get('User')) : null;
    if (user instanceof PDFDict) {
      nUserLayers++;
      const name = doc.resolve(user.get('Name'));
      for (const n of Array.isArray(name) ? name.slice(0, MAX_NODES) : [name]) layerUsers.push(textOf(doc, n));
    }
    const info = usage instanceof PDFDict ? doc.resolve(usage.get('CreatorInfo')) : null;
    if (!(info instanceof PDFDict)) continue;
    nLayers++;
    layerApps.push(textOf(doc, info.get('Creator')));
  }
  if (nLayers) {
    const names = uniq(layerApps);
    warnings.push({
      type: 'layer-creator-info',
      message: `${nLayers} layer${nLayers === 1 ? ' names' : 's name'} the app that made ${nLayers === 1 ? 'it' : 'them'} (/CreatorInfo); metaset leaves this out of the new copy.`,
      names,
      count: nLayers,
      dropped: true,
    });
  }

  if (nUserLayers) {
    const names = uniq(layerUsers);
    const one = nUserLayers === 1;
    // A /User with no usable /Name is still an entry, and still goes.
    const what = names.length ? `${nUserLayers} layer${one ? ' names' : 's name'} the people or organisation`
      : `${nUserLayers} layer${one ? ' has an entry' : 's have entries'} for the people or organisation`;
    warnings.push({
      type: 'layer-users',
      message: `${what} ${one ? 'it is' : 'they are'} meant for (/Usage /User)${names.length ? '' : ', without a name'}; "Remove everything" leaves this out and keeps the layers.`,
      names,
      count: nUserLayers,
    });
  }

  // ---- the XMP packet of an XFA form: dropped on save when it is a
  // packet of its own; XMP inside another packet or in XFA written as one
  // stream is kept, and so are packets that couldn't be read. One note for
  // each, so neither says the wrong thing about the other.
  const xfa = xfaXmp(doc, catalog);
  if (xfa?.drop.size) {
    const n = xfa.drop.size / 2;
    warnings.push({
      type: 'xfa-xmp',
      message: `The form's XFA data has ${n === 1 ? 'its own XMP metadata packet' : `${n} XMP metadata packets`}; metaset leaves ${n === 1 ? 'it' : 'them'} out of the new copy.`,
      names: [],
      count: n,
      dropped: true,
    });
  }
  if (xfa && (xfa.kept || xfa.unreadable)) {
    const parts = [];
    if (xfa.kept) parts.push("holds XMP metadata that metaset can't take out without rewriting the form; it is copied as it is");
    if (xfa.unreadable) parts.push(`has ${xfa.unreadable === 1 ? 'a packet' : `${xfa.unreadable} packets`} that couldn't be read, copied as ${xfa.unreadable === 1 ? 'it is' : 'they are'}`);
    warnings.push({
      type: 'xfa-xmp-kept',
      message: `The form's XFA data ${parts.join(', and ')}.`,
      names: [],
      count: xfa.kept,
      unreadable: xfa.unreadable,
      whole: xfa.whole,
      also: xfa.drop.size > 0,
      dropped: false,
    });
  }

  // ---- Acrobat Web Capture data (dropped on save)
  const capture = webCaptureFindings(doc, catalog);
  if (capture) {
    const n = capture.urls.length;
    warnings.push({
      type: 'web-capture',
      message: `The document keeps Acrobat Web Capture data (/SpiderInfo, /IDS, /URLS)${n ? ` with ${n === 1 ? 'the web address' : `${n} web addresses`} it was captured from` : ''}${listDates(capture.dates)}; metaset leaves it out of the new copy.`,
      names: [],
      count: n,
      urls: capture.urls,
      dates: capture.dates,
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

  // ---- XMP on pages and placed drawings (form XObjects; dropped on save).
  // A PDF or Illustrator file placed in InDesign keeps its own packet, with
  // its author, dates, app and document IDs; so can a page.
  const nPageXmp = pages.filter((p) => doc.resolve(p.get('Metadata')) instanceof PDFStream).length;
  const nFormXmp = images.formXmp;
  const nFontXmp = images.fontXmp;
  const nApXmp = images.appearanceXmp;
  const nDrawingXmp = nFormXmp + nPageXmp + nFontXmp + nApXmp;
  if (nDrawingXmp) {
    const parts = [
      nFormXmp && (nFormXmp === 1 ? '1 placed drawing' : `${nFormXmp} placed drawings`),
      nPageXmp && (nPageXmp === 1 ? '1 page' : `${nPageXmp} pages`),
      nFontXmp && (nFontXmp === 1 ? '1 font' : `${nFontXmp} fonts`),
      nApXmp && (nApXmp === 1 ? "1 annotation's appearance" : `the appearances of ${nApXmp} annotations`),
    ].filter(Boolean);
    const what = parts.length > 1 ? `${parts.slice(0, -1).join(', ')} and ${parts.at(-1)}` : parts[0];
    const one = nDrawingXmp === 1;
    warnings.push({
      type: 'drawing-xmp',
      message: `${what} ${one ? 'has its' : 'have their'} own XMP metadata; metaset leaves it out of the new copy.`,
      names: [],
      count: nDrawingXmp,
      drawings: nFormXmp,
      pages: nPageXmp,
      fonts: nFontXmp,
      annotations: nApXmp,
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

  // ---- metadata a save can't take out of an image (kept)
  const nKept = images.kept;
  if (nKept) {
    warnings.push({
      type: 'image-kept-data',
      message: `${nKept === 1 ? '1 image keeps' : `${nKept} images keep`} camera or editing data (${images.keptKinds.join(', ')}) that metaset can't take out without rewriting the picture; ${nKept === 1 ? 'it is' : 'they are'} copied with it.`,
      names: [],
      count: nKept,
      kinds: images.keptKinds,
    });
  }

  // ---- inline images after one the walk can't read (kept as they are)
  const nUnchecked = images.unchecked;
  if (nUnchecked) {
    warnings.push({
      type: 'inline-images-unchecked',
      message: `${nUnchecked === 1 ? '1 page content or drawing has' : `${nUnchecked} page contents or drawings have`} an inline image metaset can't read; inline images after the first unreadable one were not checked for camera or editing data and are copied as they are.`,
      names: [],
      count: nUnchecked,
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
