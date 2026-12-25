// Metadata inside the image data of a PDF: a JPEG (DCTDecode) can carry
// EXIF (camera make, serial number, GPS position, owner, software), XMP,
// Photoshop resources and comments in its own segments, and a JPEG 2000
// (JPXDecode) the same in XML and UUID boxes. None of it changes the
// picture, and PDF readers ignore it. A PNG (in Office media parts) keeps
// text in tEXt, zTXt and iTXt chunks (Author, Software, XMP) and EXIF in eXIf,
// a WebP keeps EXIF and XMP in chunks of their own, and a GIF keeps XMP,
// Photoshop and IPTC data in application extensions and text in comments,
// a TIFF keeps text tags, XMP, IPTC, EXIF, GPS and thumbnails in its directories,
// and an SVG keeps <metadata> and Inkscape's file names and paths.
//
//   jpegMetadata(bytes) -> ['EXIF', 'XMP', ...]  what a JPEG carries ([] if none)
//   stripJpeg(bytes)    -> Uint8Array | null     without it; null: nothing to
//                                                remove, or not a JPEG we can walk
//   jpegEnd(bytes)      -> where the JPEG ends, or -1
//   jpxMetadata(bytes), stripJpx(bytes)          the same for JPEG 2000
//   pngMetadata(bytes), stripPng(bytes)          the same for PNG (whole chunks
//                                                go; only a kept Orientation
//                                                gets a new eXIf chunk and CRC)
//   webpMetadata(bytes), stripWebp(bytes)        the same for WebP (the VP8X
//                                                flags and RIFF size follow)
//   gifMetadata(bytes), stripGif(bytes)          the same for GIF (whole
//                                                extension blocks go)
//   tiffMetadata(bytes), stripTiff(bytes)        the same for TIFF (entries go,
//                                                their values become zeros, no
//                                                offset moves)
//   svgMetadata(bytes), stripSvg(bytes)          the same for SVG (elements
//                                                and attributes are cut out,
//                                                local links shortened)
//   svgLinkKinds(bytes)                          what an SVG's local links
//                                                become, for the note
//   fileMetadata(bytes), stripFile(bytes)        any of the seven, by its signature
//
// Kept on purpose: JFIF (APP0, without a thumbnail of its own or a JFXX one), ICC colour
// profiles (APP2), SPIFF (APP8), JPEG XT (APP11), Adobe (APP14, it says how
// the colours are stored), tables and scans, and the comment a
// JPEG 2000 codestream may hold (it names the encoder, not a person). A
// photo turned by its EXIF Orientation keeps that one tag, in an EXIF block
// that holds nothing else, so apps that honour it show the picture the same
// way up. Only the first EXIF segment counts (it is the one viewers read);
// any later one goes whole.

import { isLocalTarget, shortKind, shortTarget } from './local-paths.js';

// ---------------------------------------------------------------- JPEG

const latin = (d, at, n) => String.fromCharCode(...d.subarray(at, Math.min(d.length, at + n)));

// ---- EXIF (a TIFF structure): the Orientation tag, and a block with only it

// IFD0 of a TIFF block: { le, at, count } or null.
function ifd0(t) {
  if (t.length < 8) return null;
  const le = t[0] === 0x49 && t[1] === 0x49;
  if (!le && !(t[0] === 0x4d && t[1] === 0x4d)) return null;
  const u16 = (o) => (le ? t[o] | (t[o + 1] << 8) : (t[o] << 8) | t[o + 1]);
  const u32 = (o) => (le ? (t[o] | (t[o + 1] << 8) | (t[o + 2] << 16) | (t[o + 3] << 24)) >>> 0 : ((t[o] << 24) | (t[o + 1] << 16) | (t[o + 2] << 8) | t[o + 3]) >>> 0);
  const at = u32(4);
  if (at < 8 || at + 2 > t.length) return null;
  const count = u16(at);
  if (at + 2 + count * 12 > t.length) return null;
  return { u16, u32, at, count };
}

// 2..8 when the picture is turned or mirrored, else null.
function orientation(t) {
  const i = ifd0(t);
  if (!i) return null;
  for (let n = 0; n < i.count; n++) {
    const e = i.at + 2 + n * 12;
    if (i.u16(e) === 0x0112 && i.u16(e + 2) === 3) {
      const v = i.u16(e + 8);
      return v >= 2 && v <= 8 ? v : null;
    }
  }
  return null;
}

// A block that holds the Orientation tag and nothing else: not metadata.
// IFD0 comes right after the header, and anything after the IFD is zeros,
// so no bytes of its own are kept with it.
function orientationOnly(t) {
  const i = ifd0(t);
  if (!i || i.at !== 8 || i.count !== 1 || i.u16(i.at + 2) !== 0x0112) return false;
  const next = i.at + 2 + 12;
  return next + 4 <= t.length && i.u32(next) === 0 && t.length <= next + 4 + 8 && t.subarray(next + 4).every((b) => b === 0);
}

// Big-endian TIFF: header, IFD0 with one entry (Orientation), no next IFD.
const orientationTiff = (v) => new Uint8Array([0x4d, 0x4d, 0, 42, 0, 0, 0, 8, 0, 1, 0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, v, 0, 0, 0, 0, 0, 0]);

const concat = (pieces) => {
  const out = new Uint8Array(pieces.reduce((n, x) => n + x.length, 0));
  let o = 0;
  for (const x of pieces) {
    out.set(x, o);
    o += x.length;
  }
  return out;
};

// What a marker segment is, if it is metadata: its label, else null.
function jpegKind(d, marker, at, len) {
  const head = latin(d, at + 4, Math.min(len - 2, 32));
  if (marker === 0xe1) {
    if (head.startsWith('Exif')) return orientationOnly(d.subarray(at + 10, at + 2 + len)) ? null : 'EXIF';
    if (head.startsWith('http://ns.adobe.com/xap/') || head.startsWith('http://ns.adobe.com/xmp/')) return 'XMP';
    return 'APP1';
  }
  if (marker === 0xe0 && head.startsWith('JFXX\0')) return 'thumbnail'; // a JFIF extension: a small copy, maybe from before a crop
  // The JFIF header itself can carry an uncompressed thumbnail too (its
  // width and height are the 13th and 14th bytes); stripJpeg keeps the header without it.
  if (marker === 0xe0 && head.startsWith('JFIF\0') && len >= 16 && (d[at + 16] || d[at + 17])) return 'thumbnail';
  // Any other APP0, such as Canon's CIFF block ("HEAPJPGM": owner name,
  // serial number, capture time). Only the JFIF header stays.
  if (marker === 0xe0 && !head.startsWith('JFIF\0')) return 'APP0';
  if (marker === 0xe2 && head.startsWith('MPF\0')) return 'MPF'; // offsets of pictures appended after the first
  if (marker === 0xe2 && head.startsWith('FPXR\0')) return 'FlashPix'; // Kodak, Casio, Samsung: camera data and a preview
  // Samsung, GE: a large preview from before any edit, its first segment
  // starting with FF D8 FF DB, the rest of it in APP2 segments with no header.
  if (marker === 0xe2 && /^(?:QVGA\0|BGTH)?\xff\xd8\xff\xdb/.test(head)) return 'thumbnail';
  if (marker === 0xe2 && !head.startsWith('ICC_PROFILE\0')) return 'APP2';
  // APP3 to APP10 and APP15: camera makers' and apps' own data, such as
  // Kodak "Meta", Ricoh "RMETA", GoPro (model, firmware and serial number),
  // Pentax and Qualcomm camera settings. A SPIFF header (APP8) is a file
  // header like JFIF and stays.
  if ((marker >= 0xe3 && marker <= 0xea && !(marker === 0xe8 && head.startsWith('SPIFF\0'))) || marker === 0xef) return `APP${marker - 0xe0}`;
  if (marker === 0xec) return 'APP12'; // "Ducky" (Save for Web: quality and copyright) or old camera info
  if (marker === 0xed) return 'Photoshop';
  if (marker === 0xfe) return 'comment';
  return null;
}

// Walk the markers: { parts: [[start, end, kind|null, marker, stray, cut]],
// end } or null when the data does not walk as a JPEG. start includes any
// 0xFF fill bytes; marker is where the segment's own 0xFF xx is. Scans are
// followed to their next marker, so progressive files (several scans, tables
// between them) walk too. Stray bytes between segments are skipped as libjpeg
// and pdf.js do (up to the next 0xFF that starts a marker); they are a part of
// their own with stray set, which decoders ignore and stripJpeg leaves out.
// A file cut short once a scan has started walks, wherever the cut is (in a
// scan, in the tables between scans, or right after a segment): the segment
// that was cut stays as it is, or goes whole when it is metadata (cut set).
function walkJpeg(d) {
  const w = walkMarkers(d);
  if (w) {
    markC2pa(d, w.parts);
    markLaterExif(d, w.parts);
  }
  return w;
}

// An EXIF (APP1 "Exif") segment, whatever it holds.
const isExif = (d, at) => at !== undefined && d[at + 1] === 0xe1 && latin(d, at + 4, 4) === 'Exif';

// Viewers read the first EXIF segment and ignore the rest, so a later one,
// even with only an Orientation, is data nobody sees: it is reported and goes.
function markLaterExif(d, parts) {
  const exif = parts.filter(([, , , at, stray]) => !stray && isExif(d, at));
  for (const x of exif.slice(1)) x[2] ||= 'EXIF';
}

function walkMarkers(d) {
  if (!(d instanceof Uint8Array) || d.length < 4 || d[0] !== 0xff || d[1] !== 0xd8) return null;
  const parts = [[0, 2, null]];
  let p = 2;
  let image = false; // a scan has started
  while (p < d.length) {
    if (d[p] !== 0xff) {
      let s = p;
      for (;;) {
        while (s < d.length && d[s] !== 0xff) s++;
        let t = s;
        while (t < d.length && d[t] === 0xff) t++;
        if (t >= d.length) return null;
        if (d[t] !== 0x00) break;
        s = t + 1; // 0xFF00 is not a marker either
      }
      parts.push([p, s, null, undefined, true]);
      p = s;
      continue;
    }
    let q = p;
    while (q < d.length && d[q] === 0xff) q++; // fill bytes
    if (q >= d.length) return image ? { parts: [...parts, [p, d.length, null]], end: d.length } : null;
    const m = d[q];
    const at = q - 1;
    if (m === 0xd9) return { parts: [...parts, [p, q + 1, null]], end: q + 1 };
    if (m === 0x01 || (m >= 0xd0 && m <= 0xd7)) {
      parts.push([p, q + 1, null]);
      p = q + 1;
      continue;
    }
    if (m === 0x00 || m === 0xd8) return null;
    image ||= m === 0xda;
    const len = q + 2 < d.length ? (d[q + 1] << 8) | d[q + 2] : -1;
    if (len >= 0 && len < 2) return null;
    if (len < 0 || q + 1 + len > d.length) {
      // Cut short in this segment: as in a scan, once the image data has
      // started, the rest is read. Metadata goes, anything else stays.
      if (!image) return null;
      const kind = len < 0 ? null : jpegKind(d, m, at, d.length - q - 1) ?? (m === 0xe1 ? 'EXIF' : null);
      parts.push([p, d.length, kind, len < 0 ? undefined : at, false, true]);
      return { parts, end: d.length };
    }
    let end = q + 1 + len;
    const kind = jpegKind(d, m, at, len);
    if (m === 0xda) {
      // Entropy-coded data: up to the next marker that is not 0xFF00 or a restart.
      while (end < d.length) {
        if (d[end] === 0xff && end + 1 < d.length) {
          const n = d[end + 1];
          if (n !== 0x00 && n !== 0xff && !(n >= 0xd0 && n <= 0xd7)) break;
        }
        end++;
      }
      if (end >= d.length) return { parts: [...parts, [p, d.length, null]], end: d.length }; // cut short: keep the rest
    }
    parts.push([p, end, kind, at]);
    p = end;
  }
  // Cut short right after a segment, such as the tables between two scans.
  return image ? { parts, end: d.length } : null;
}

// Content Credentials (C2PA) in APP11: JUMBF boxes split over segments that
// share a box instance number (En). The first segment's description box
// ('jumd') has the C2PA type, whose UUID starts with the bytes "c2pa"; every
// segment of that instance goes. Other APP11 data (JPEG XT) stays.
function markC2pa(d, parts) {
  const app11 = parts.filter(([, , , at]) => at !== undefined && d[at + 1] === 0xeb && latin(d, at + 4, 2) === 'JP');
  const en = (at) => (d[at + 6] << 8) | d[at + 7];
  const c2pa = new Set(app11.filter(([, b, , at]) => latin(d, at + 12, Math.min(80, b - at - 12)).includes('jumdc2pa')).map(([, , , at]) => en(at)));
  for (const x of app11) if (c2pa.has(en(x[3]))) x[2] = 'Content Credentials';
}

// Bytes after the end of the picture that are more than line breaks: phones
// append a second picture there (a depth or gain map) with its own EXIF.
const trailing = (d, end) => d.subarray(end).some((b) => b !== 0x0a && b !== 0x0d && b !== 0x20 && b !== 0x09 && b !== 0x00);

// Where the JPEG at the start of d ends (after its end marker), or -1 when
// it does not walk: for a JPEG inline in a PDF page, whose length nothing gives.
export const jpegEnd = (d) => walkJpeg(d)?.end ?? -1;

export function jpegMetadata(d) {
  const w = walkJpeg(d);
  if (!w) return [];
  const kinds = new Set(w.parts.map(([, , k]) => k).filter(Boolean));
  if (trailing(d, w.end)) kinds.add('appended data');
  return [...kinds];
}

export function stripJpeg(d) {
  const w = walkJpeg(d);
  if (!w) return null;
  if (w.parts.every(([, , k]) => !k) && !trailing(d, w.end)) return null;
  const pieces = [];
  let first = true; // only the first EXIF segment's Orientation is put back
  for (const [a, b, k, at, stray, cut] of w.parts) {
    if (stray) continue;
    const exif = isExif(d, at) && first;
    if (exif) first = false;
    if (!k) pieces.push(d.subarray(a, b));
    else if (cut) continue; // a cut segment of metadata goes whole
    else if (k === 'thumbnail' && latin(d, at + 4, 5) === 'JFIF\0') {
      // The JFIF header stays, with no thumbnail (width and height 0).
      pieces.push(new Uint8Array([0xff, 0xe0, 0, 16]), d.subarray(at + 4, at + 16), new Uint8Array([0, 0]));
    } else if (k === 'EXIF' && exif) {
      const v = orientation(d.subarray(at + 10, b));
      if (v) {
        const body = concat([new Uint8Array([0x45, 0x78, 0x69, 0x66, 0, 0]), orientationTiff(v)]);
        pieces.push(new Uint8Array([0xff, 0xe1, (body.length + 2) >> 8, (body.length + 2) & 0xff]), body);
      }
    }
  }
  return concat(pieces);
}

// ---------------------------------------------------------------- JPEG 2000

const JPX_DROP = { 'xml ': 'XML', uuid: 'UUID', uinf: 'UUID', jp2i: 'IPR' };
// Superboxes: boxes made of boxes, looked into for metadata and fragment tables.
const JPX_SUPER = new Set(['jp2h', 'res ', 'uinf', 'asoc', 'jpch', 'jplh', 'cgrp', 'ftbl', 'comp', 'drep', 'jumb']);

// Boxes between `from` and `to`: [[start, end, type, header]] or null (broken).
function boxesIn(d, from, to) {
  const boxes = [];
  let p = from;
  while (p < to) {
    if (p + 8 > to) return null;
    let len = ((d[p] << 24) | (d[p + 1] << 16) | (d[p + 2] << 8) | d[p + 3]) >>> 0;
    const type = latin(d, p + 4, 4);
    let header = 8;
    if (len === 1) {
      if (p + 16 > to) return null;
      const hi = ((d[p + 8] << 24) | (d[p + 9] << 16) | (d[p + 10] << 8) | d[p + 11]) >>> 0;
      const lo = ((d[p + 12] << 24) | (d[p + 13] << 16) | (d[p + 14] << 8) | d[p + 15]) >>> 0;
      len = hi * 2 ** 32 + lo;
      header = 16;
      if (len < 16) return null;
    } else if (len === 0) len = to - p; // the last box runs to the end
    else if (len < 8) return null;
    if (p + len > to) return null;
    boxes.push([p, p + len, type, header]);
    p += len;
  }
  return boxes;
}

// Top-level boxes, or null (a bare codestream, or broken).
function walkJpx(d) {
  if (!(d instanceof Uint8Array) || d.length < 12 || latin(d, 4, 4) !== 'jP  ') return null;
  return boxesIn(d, 0, d.length);
}

// The types of the boxes inside a superbox, at any depth (what walks).
function nestedTypes(d, [a, b, type, header], out = new Set(), depth = 0) {
  if (!JPX_SUPER.has(type) || depth > 32) return out;
  for (const x of boxesIn(d, a + header, b) ?? []) {
    out.add(x[2]);
    nestedTypes(d, x, out, depth + 1);
  }
  return out;
}

// What a top-level box holds that is metadata: { kinds, drop }. A box in
// JPX_DROP goes whole; so does an association (asoc), which only ties
// labels and metadata to the picture. Metadata deeper in other boxes is
// reported but stays: taking it out would mean rewriting those boxes.
function jpxBox(d, box) {
  const t = box[2];
  if (JPX_DROP[t]) return { kinds: [JPX_DROP[t]], drop: true };
  // Content Credentials (C2PA): a JUMBF box whose description has the C2PA type.
  if (t === 'jumb' && latin(d, box[0] + box[3] + 4, 8) === 'jumdc2pa') return { kinds: ['Content Credentials'], drop: true };
  const kinds = [...nestedTypes(d, box)].map((x) => JPX_DROP[x]).filter(Boolean);
  return { kinds, drop: t === 'asoc' && kinds.length > 0 };
}

export function jpxMetadata(d) {
  const boxes = walkJpx(d);
  return boxes ? [...new Set(boxes.flatMap((b) => jpxBox(d, b).kinds))] : [];
}

export function stripJpx(d) {
  const boxes = walkJpx(d);
  // A fragment table points at codestream bytes by their offset in the file:
  // taking a box out before them would break the picture.
  if (!boxes || boxes.some((b) => b[2] === 'ftbl' || nestedTypes(d, b).has('ftbl'))) return null;
  const keep = boxes.filter((b) => !jpxBox(d, b).drop);
  if (keep.length === boxes.length) return null;
  const out = new Uint8Array(keep.reduce((n, [a, b]) => n + b - a, 0));
  let o = 0;
  for (const [a, b] of keep) {
    out.set(d.subarray(a, b), o);
    o += b - a;
  }
  return out;
}

// ---------------------------------------------------------------- PNG

const PNG_SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
// Kept: everything else, colour (iCCP, sRGB, gAMA, cHRM), pHYs, the image.
// Before eXIf was registered (2017), ImageMagick and ExifTool wrote EXIF as
// exIf (the same TIFF block) or zxIf (compressed).
const PNG_DROP = { tEXt: 'text', zTXt: 'text', iTXt: 'text', eXIf: 'EXIF', exIf: 'EXIF', zxIf: 'EXIF', tIME: 'time', caBX: 'Content Credentials' };

let CRC_TABLE = null;
function crc32(bytes) {
  if (!CRC_TABLE) {
    CRC_TABLE = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      CRC_TABLE[n] = c >>> 0;
    }
  }
  let c = ~0;
  for (const b of bytes) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8);
  return ~c >>> 0;
}

const pngChunk = (type, body) => {
  const t = new Uint8Array([...type].map((ch) => ch.charCodeAt(0)));
  const crc = crc32(concat([t, body]));
  const n = body.length;
  return concat([new Uint8Array([n >>> 24, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff]), t, body,
    new Uint8Array([crc >>> 24, (crc >>> 16) & 0xff, (crc >>> 8) & 0xff, crc & 0xff])]);
};
// The TIFF block of an eXIf or exIf chunk (some writers start it with "Exif\0\0").
const pngTiff = (d, a, b) => (latin(d, a + 8, 6) === 'Exif\0\0' ? d.subarray(a + 14, b - 4) : d.subarray(a + 8, b - 4));
const pngExif = (t) => t === 'eXIf' || t === 'exIf';
// The kind of a chunk that goes, or null (the EXIF chunk that counts stays
// when it holds only an Orientation; later is set on any other EXIF chunk).
const pngKind = (d, [a, b, t, later]) => (pngExif(t) && !later && orientationOnly(pngTiff(d, a, b)) ? null : PNG_DROP[t] ?? null);

// A PNG may hold one eXIf chunk, and viewers read the first: that one counts,
// or the first exIf when there is no eXIf. Any other goes whole, even with
// only an Orientation, so a save keeps at most one.
function markLaterPngExif(parts) {
  const exif = parts.filter(([, , t]) => pngExif(t));
  const counted = exif.find(([, , t]) => t === 'eXIf') ?? exif[0];
  for (const x of exif) if (x !== counted) x[3] = true;
}

// Chunks: { parts: [[start, end, type, later]], end } or null when it is not a PNG
// that walks (a broken chunk type, or no IEND before the image data). A file
// cut short once its image data (IDAT) has started walks, as a JPEG cut
// short in a scan does: browsers show what came, so a cut image chunk stays
// as it is, and the chunks before it are cleaned.
function walkPng(d) {
  const w = walkChunks(d);
  if (w) markLaterPngExif(w.parts);
  return w;
}

function walkChunks(d) {
  if (!(d instanceof Uint8Array) || d.length < 8 || PNG_SIG.some((b, i) => d[i] !== b)) return null;
  const parts = [[0, 8, null]];
  let p = 8;
  let image = false;
  while (p + 12 <= d.length) {
    const len = ((d[p] << 24) | (d[p + 1] << 16) | (d[p + 2] << 8) | d[p + 3]) >>> 0;
    const type = latin(d, p + 4, 4);
    if (!/^[A-Za-z]{4}$/.test(type)) return null;
    image ||= type === 'IDAT';
    if (p + 12 + len > d.length) break;
    parts.push([p, p + 12 + len, type]);
    p += 12 + len;
    if (type === 'IEND') return { parts, end: p };
  }
  if (!image) return null;
  // The chunk that was cut: metadata goes, anything else stays.
  if (p < d.length) parts.push([p, d.length, p + 8 <= d.length ? latin(d, p + 4, 4) : null]);
  return { parts, end: d.length };
}

export function pngMetadata(d) {
  const w = walkPng(d);
  if (!w) return [];
  const kinds = new Set(w.parts.map((x) => pngKind(d, x)).filter(Boolean));
  if (trailing(d, w.end)) kinds.add('appended data');
  return [...kinds];
}

export function stripPng(d) {
  const w = walkPng(d);
  if (!w) return null;
  if (w.parts.every((x) => !pngKind(d, x)) && !trailing(d, w.end)) return null;
  const pieces = [];
  for (const x of w.parts) {
    const [a, b, t] = x;
    if (!pngKind(d, x)) pieces.push(d.subarray(a, b));
    else if (pngExif(t) && !x[3]) {
      const v = orientation(pngTiff(d, a, b));
      if (v) pieces.push(pngChunk('eXIf', orientationTiff(v)));
    }
  }
  return concat(pieces);
}

// ---------------------------------------------------------------- WebP

// A RIFF file: "RIFF", the size of what follows (little-endian), "WEBP", then
// chunks (FourCC, size, data, a pad byte when the size is odd). An extended
// file starts with a VP8X chunk whose flags say whether EXIF and XMP chunks
// follow (0x08 and 0x04). Kept: VP8X, ICCP, ALPH, ANIM/ANMF and the image.
const WEBP_DROP = { EXIF: 'EXIF', 'XMP ': 'XMP' };
const u32le = (d, o) => (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0;
const le32 = (n) => new Uint8Array([n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, n >>> 24]);

// Chunks: { parts: [[start, end, type, cut]], end } or null when it does not
// walk. A file cut short (its RIFF size larger than the file, or the end of
// its last chunk missing) once its image data (VP8, VP8L, ALPH or ANMF) has
// started walks, as a PNG cut short in its image data does: browsers show
// what came, so a cut image chunk stays as it is, a cut EXIF or XMP chunk
// goes, and the chunks before it are cleaned. As libwebp does, an odd RIFF
// size that leaves out the last chunk's pad byte, a last chunk whose pad byte
// is missing (the RIFF size counting it or not) and bytes after the last chunk
// are taken as they come; anything more than a pad byte off does not walk.
const WEBP_IMAGE = new Set(['VP8 ', 'VP8L', 'ALPH', 'ANMF']);
function walkWebp(d) {
  if (!(d instanceof Uint8Array) || d.length < 20 || latin(d, 0, 4) !== 'RIFF' || latin(d, 8, 4) !== 'WEBP') return null;
  const end = 8 + u32le(d, 4);
  const limit = Math.min(end + (end % 2), d.length);
  const parts = [];
  let image = false;
  let p = 12;
  while (p + 8 <= limit) {
    const type = latin(d, p, 4);
    const stop = p + 8 + u32le(d, p + 4);
    const next = stop + (u32le(d, p + 4) % 2);
    if (!/^[\x20-\x7e]{4}$/.test(type)) return null;
    image ||= WEBP_IMAGE.has(type);
    if (stop > limit) break;
    // The last chunk without its pad byte.
    if (next > limit) {
      parts.push([p, stop, type]);
      p = stop;
      break;
    }
    parts.push([p, next, type]);
    p = next;
  }
  // (A RIFF size one byte over stops the walk a byte short of the limit when
  // bytes follow: those are trailing bytes too.)
  if (p <= limit && Math.abs(end - p) <= 1) return parts.length ? { parts, end: p } : null;
  // Cut short: only when the file ends early, and only in the image data.
  if (limit !== d.length || !image) return null;
  // The chunk that was cut: EXIF and XMP go, anything else stays.
  if (p < limit) parts.push([p, limit, p + 4 <= limit ? latin(d, p, 4) : null, true]);
  return { parts, end: limit };
}

// The TIFF block of an EXIF chunk (some writers start it with "Exif\0\0").
const webpTiff = (d, a, b) => (latin(d, a + 8, 6) === 'Exif\0\0' ? d.subarray(a + 14, b) : d.subarray(a + 8, b));
// (A WebP may hold one EXIF chunk, and viewers read the first: any later one
// is marked and goes whole, even with only an Orientation, as in a PNG.)
const webpKind = (d, [a, b, t, cut, later]) => (t === 'EXIF' && !cut && !later && orientationOnly(webpTiff(d, a, b)) ? null : WEBP_DROP[t] ?? null);
function walkWebpExif(d) {
  const w = walkWebp(d);
  if (w) w.parts.filter(([, , t]) => t === 'EXIF').slice(1).forEach((x) => { x[4] = true; });
  return w;
}

export function webpMetadata(d) {
  const w = walkWebpExif(d);
  if (!w) return [];
  const kinds = new Set(w.parts.map((x) => webpKind(d, x)).filter(Boolean));
  if (trailing(d, w.end)) kinds.add('appended data');
  return [...kinds];
}

export function stripWebp(d) {
  const w = walkWebpExif(d);
  if (!w) return null;
  if (w.parts.every((x) => !webpKind(d, x)) && !trailing(d, w.end)) return null;
  const pieces = [];
  let exif = false;
  let xmp = false;
  for (const x of w.parts) {
    const [a, b, t] = x;
    if (!webpKind(d, x)) {
      // A whole chunk goes in with a zero pad byte, whatever it had there.
      const size = x[3] ? -1 : u32le(d, a + 4);
      pieces.push(size < 0 ? d.subarray(a, b) : d.subarray(a, a + 8 + size));
      if (size % 2 === 1) pieces.push(new Uint8Array(1));
      exif ||= t === 'EXIF';
      xmp ||= t === 'XMP ';
    } else if (t === 'EXIF' && !x[3] && !x[4]) {
      const v = orientation(webpTiff(d, a, b));
      if (v) {
        const tiff = orientationTiff(v);
        pieces.push(new Uint8Array([0x45, 0x58, 0x49, 0x46]), le32(tiff.length), tiff);
        exif = true;
      }
    }
  }
  const body = concat(pieces);
  // The VP8X flags say only what is still there.
  const vp8x = w.parts[0][2] === 'VP8X' && w.parts[0][1] - w.parts[0][0] >= 9 ? 8 : -1;
  if (vp8x >= 0) body[vp8x] = (body[vp8x] & ~0x0c) | (exif ? 0x08 : 0) | (xmp ? 0x04 : 0);
  return concat([new Uint8Array([0x52, 0x49, 0x46, 0x46]), le32(body.length + 4), new Uint8Array([0x57, 0x45, 0x42, 0x50]), body]);
}

// ---------------------------------------------------------------- GIF

// "GIF87a"/"GIF89a", the screen descriptor (7 bytes) and its colour table,
// then blocks: extensions (0x21, a label, data in sub-blocks that end with an
// empty one), images (0x2C, a 9-byte descriptor, a colour table, the LZW
// code size and sub-blocks) and the trailer (0x3B). Photoshop and ExifTool
// put XMP in an application extension ("XMP DataXMP", the packet followed by
// a 258-byte ramp so it walks as sub-blocks), ImageMagick its Photoshop and
// IPTC profiles ("MGK8BIM0000", "MGKIPTC0000"), and GIMP and others write a
// comment extension (0xFE). Kept: the looping (NETSCAPE2.0, ANIMEXTS1.0) and
// ICC (ICCRGBG1012) extensions, frame timing, plain text drawn on the
// picture, and the frames.
const GIF_APP = { 'XMP DataXMP': 'XMP', MGK8BIM0000: 'Photoshop', MGKIPTC0000: 'IPTC' };

// Blocks: { parts: [[start, end, kind|null]], end } or null when it does not
// walk. A file that ends without its trailer, or is cut short, once a frame
// has started walks, as a PNG cut short in its image data does: a frame cut
// short stays as it is.
function walkGif(d) {
  if (!(d instanceof Uint8Array) || d.length < 13 || !/^GIF8[79]a$/.test(latin(d, 0, 6))) return null;
  const table = (packed) => (packed & 0x80 ? 3 << ((packed & 7) + 1) : 0);
  // Past the sub-blocks that start at p, or -1 when they run off the end.
  const blocks = (p) => {
    while (p < d.length && d[p] !== 0) p += 1 + d[p];
    return p < d.length ? p + 1 : -1;
  };
  let p = 13 + table(d[10]);
  const parts = [[0, p, null]];
  let image = false;
  while (p < d.length) {
    const b = d[p];
    if (b === 0x3b) {
      parts.push([p, p + 1, null]);
      return { parts, end: p + 1 };
    }
    let next = -1;
    let kind = null;
    if (b === 0x21) {
      if (p + 2 < d.length) next = blocks(p + 2);
      if (d[p + 1] === 0xfe) kind = 'comment';
      else if (d[p + 1] === 0xff && d[p + 2] === 11) kind = GIF_APP[latin(d, p + 3, 11)] ?? null;
    } else if (b === 0x2c) {
      image = true;
      if (p + 10 < d.length) next = blocks(p + 10 + table(d[p + 9]) + 1);
    } else return null;
    if (next < 0) {
      // Cut short in this block: metadata goes, a frame stays.
      if (!image) return null;
      parts.push([p, d.length, kind]);
      return { parts, end: d.length };
    }
    parts.push([p, next, kind]);
    p = next;
  }
  // No trailer after the last block.
  return image && p === d.length ? { parts, end: p } : null;
}

export function gifMetadata(d) {
  const w = walkGif(d);
  if (!w) return [];
  const kinds = new Set(w.parts.map(([, , k]) => k).filter(Boolean));
  if (trailing(d, w.end)) kinds.add('appended data');
  return [...kinds];
}

export function stripGif(d) {
  const w = walkGif(d);
  if (!w) return null;
  if (w.parts.every(([, , k]) => !k) && !trailing(d, w.end)) return null;
  return concat(w.parts.filter(([, , k]) => !k).map(([a, b]) => d.subarray(a, b)));
}

// ---------------------------------------------------------------- TIFF

// A TIFF ("II*\0" or "MM\0*") is a header, then a chain of image file
// directories (IFDs), each a count, 12-byte entries (tag, type, count, and
// the value or its offset) and the offset of the next IFD. Pictures, scans
// and exports keep the artist, the software, the document and computer
// names, a description and dates as text tags, XMP (tag 700), IPTC (33723),
// Photoshop data (34377) and Photoshop layers (37724) as blobs, and camera
// data and the GPS position in EXIF and GPS IFDs. Taking bytes out would
// move every offset in the file, so nothing moves: those entries leave their
// IFD (the entries after them move up, the freed 12 bytes become zeros) and
// the bytes of their values are zeroed. The picture data, the tags that say
// how to draw it (size, colour, compression, strips and tiles, Orientation,
// ICC) and the EXIF image size and colour space stay. Every IFD in the chain
// is cleaned, and so are the pages in SubIFDs. A reduced-resolution copy of
// the picture (NewSubfileType 254 with bit 0 set and bit 1, a page, clear,
// or the older SubfileType 255 = 2), in the chain after IFD0 or in SubIFDs,
// is a thumbnail, as in a JPEG: it can show the picture before a crop or an
// edit. Its IFD is unlinked (the previous next-IFD offset, or the SubIFDs
// entry, skips it; nothing else moves), and the IFD, its values and its
// strips, tiles or JPEG become zeros. Full-resolution pages stay, and so does
// every IFD of a DNG (DNGVersion 50706 in IFD0), whose previews the format
// expects. A BigTIFF ("II+\0", 64-bit
// offsets) is not cleaned: tiffMetadata reports nothing and stripTiff
// returns null. Neither is a classic TIFF that does not walk (a broken IFD,
// more than 1024 IFDs, or more offset numbers than the file has bytes):
// isUnreadableTiff tells those apart, so the caller can say so.
const TIFF_SIZE = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 6: 1, 7: 1, 8: 2, 9: 4, 10: 8, 11: 4, 12: 8, 13: 4 };
// DocumentName, ImageDescription, Make, Model, PageName, Software, DateTime,
// Artist, HostComputer, OPI ImageID (the path of the original picture),
// Copyright, and Windows' XPTitle to XPSubject.
const TIFF_TEXT = new Set([269, 270, 271, 272, 285, 305, 306, 315, 316, 32781, 33432, 0x9c9b, 0x9c9c, 0x9c9d, 0x9c9e, 0x9c9f]);
// DNG tags that name the camera or the raw file the picture was made from:
// UniqueCameraModel, LocalizedCameraModel, CameraSerialNumber, RawDataUniqueID,
// DNGPrivateData (a copy of the maker note), OriginalRawFileName and
// OriginalRawFileData (that file whole, with its own metadata). The DNG
// version and the colour and calibration tags stay.
const TIFF_DNG = new Set([50708, 50709, 50735, 50740, 50781, 50827, 50828]);
// Photoshop also keeps the layers of a layered TIFF in ImageSourceData
// (37724): each layer whole, with its name, hidden layers and what a crop
// left outside the canvas. Only Photoshop reads them; the strips hold the
// flattened picture every app draws.
const TIFF_BLOB = { 700: 'XMP', 33723: 'IPTC', 34377: 'Photoshop', 37724: 'Photoshop layers' };
const TIFF_EXIF = 34665;
const TIFF_GPS = 34853;
const TIFF_INTEROP = 40965;
const TIFF_SUBIFDS = 330;
// Where an IFD keeps its picture, as offset and byte-count tags: strips,
// tiles, and the old-style JPEG (JPEGInterchangeFormat and its length) that
// an IFD1 thumbnail often is.
const TIFF_PICTURE = [[273, 279], [324, 325], [513, 514]];
// In the EXIF IFD: its version, FlashPix version, colour space, image size,
// components configuration and the interoperability IFD stay.
const EXIF_PLAIN = new Set([0x9000, 0xa000, 0xa001, 0xa002, 0xa003, 0x9101, TIFF_INTEROP]);

const tiffOrder = (d) => (d[0] === 0x49 && d[1] === 0x49 ? true : d[0] === 0x4d && d[1] === 0x4d ? false : null);
/** A BigTIFF, which metaset does not clean. */
export const isBigTiff = (d) => d instanceof Uint8Array && d.length >= 4 && tiffOrder(d) !== null
  && (tiffOrder(d) ? d[2] === 43 && d[3] === 0 : d[2] === 0 && d[3] === 43);

// { ifds: [{ at, count, drop: Set(entry index), patch: Map(entry index ->
// 12 new bytes), next: 4 new bytes or undefined }], keep, zero, writes,
// kinds } or null when it is not a classic TIFF that walks. keep and zero
// are byte ranges: what the kept entries use, and what the dropped ones
// held; writes are [offset, bytes] put in last (the header's IFD0 offset and
// the SubIFDs arrays that skip a thumbnail).
function walkTiff(d) {
  if (!(d instanceof Uint8Array) || d.length < 8) return null;
  const le = tiffOrder(d);
  if (le === null) return null;
  const u16 = (o) => (le ? d[o] | (d[o + 1] << 8) : (d[o] << 8) | d[o + 1]);
  const u32 = (o) => (le ? (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0 : ((d[o] << 24) | (d[o + 1] << 16) | (d[o + 2] << 8) | d[o + 3]) >>> 0);
  if (u16(2) !== 42) return null;
  const ifds = [];
  const keep = [[0, 8]];
  const zero = [];
  const kinds = new Set();
  const seen = new Set();
  const writes = [];
  // IFDs zeroed as part of a thumbnail (wholes) and the thumbnails themselves.
  const wholes = new Set();
  const thumbs = new Set();
  const b16 = (v) => (le ? [v & 0xff, (v >> 8) & 0xff] : [(v >> 8) & 0xff, v & 0xff]);
  const b32 = (v) => (le ? [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, v >>> 24] : [v >>> 24, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff]);
  const fits = (at) => at >= 8 && at + 2 <= d.length && at + 2 + u16(at) * 12 + 4 <= d.length;
  const entry = (at, n) => {
    const e = at + 2 + n * 12;
    const type = u16(e + 2);
    const size = (TIFF_SIZE[type] ?? 0) * u32(e + 4);
    const off = size > 4 ? u32(e + 8) : e + 8;
    return { tag: u16(e), type, size, off, inline: size <= 4, ok: off + size <= d.length };
  };
  // Offset arrays are read at most once per byte of the file in all: more
  // means arrays that overlap on purpose, and the walk gives up.
  let budget = d.length;
  const numbers = (x) => {
    if (!x.ok || ![3, 4, 13].includes(x.type)) return [];
    const w = x.type === 3 ? 2 : 4;
    budget -= x.size / w;
    if (budget < 0) return [];
    const out = [];
    for (let o = x.off; o < x.off + x.size; o += w) out.push(w === 2 ? u16(o) : u32(o));
    return out;
  };
  // An IFD that goes whole (GPS): its entries and their values become zeros.
  // A thumbnail (whole set) also loses its picture (strips, tiles or an
  // old-style JPEG) and the IFDs it points to.
  const zeroIfd = (at, whole = false, depth = 0) => {
    if (seen.has(at) || !fits(at) || depth > 8) return;
    seen.add(at);
    if (whole) wholes.add(at);
    const count = u16(at);
    zero.push([at, at + 2 + count * 12 + 4]);
    const data = {};
    for (let n = 0; n < count; n++) {
      const x = entry(at, n);
      if (!x.inline && x.ok) zero.push([x.off, x.off + x.size]);
      data[x.tag] = x;
    }
    if (!whole) return;
    for (const [o, c] of TIFF_PICTURE) {
      if (!data[o] || !data[c]) continue;
      const lens = numbers(data[c]);
      numbers(data[o]).forEach((p, i) => zero.push([p, p + (lens[i] ?? 0)]));
    }
    for (const t of [TIFF_SUBIFDS, TIFF_EXIF, TIFF_GPS]) if (data[t]) for (const p of numbers(data[t])) zeroIfd(p, true, depth + 1);
  };
  // A reduced-resolution copy that is not a page, in any TIFF but a DNG.
  const tagValue = (at, tag) => {
    for (let n = 0; n < u16(at); n++) {
      const x = entry(at, n);
      if (x.tag === tag && x.inline && x.size) return x.type === 3 ? u16(x.off) : x.type === 4 ? u32(x.off) : null;
    }
    return null;
  };
  const dng = fits(u32(4)) && Array.from({ length: u16(u32(4)) }, (_, n) => entry(u32(4), n).tag).includes(50706);
  const thumbnail = (at) => {
    if (dng || seen.has(at) || !fits(at)) return false;
    // NewSubfileType decides; the older SubfileType only when it is missing.
    const t = tagValue(at, 254);
    return t !== null ? (t & 1) === 1 && (t & 2) === 0 : tagValue(at, 255) === 2;
  };
  const isThumb = (at) => thumbs.has(at) || thumbnail(at);
  // An IFD already read and kept: an offset metaset writes that points to
  // one would make a loop, so it becomes 0 (or leaves a SubIFDs list).
  const walked = (at) => seen.has(at) && !wholes.has(at);
  // kind: 'image' (the chain and SubIFDs), 'exif', or 'plain' (kept as it is).
  // The offset of the next IFD, 0 at the end; -1 when it does not walk.
  // An IFD zeroed with a thumbnail that a kept entry also points to (an EXIF
  // IFD both share, say) is walked after all: what it keeps is kept. The
  // chain and SubIFDs skip a thumbnail before they get here.
  const visit = (at, kind, depth) => {
    if (seen.has(at) && !wholes.delete(at)) return 0;
    if (!fits(at) || depth > 8 || seen.size > 1024) return -1;
    seen.add(at);
    const count = u16(at);
    keep.push([at, at + 2 + count * 12 + 4]);
    const drop = new Set();
    const patch = new Map();
    const data = {};
    for (let n = 0; n < count; n++) {
      const x = entry(at, n);
      let label = null;
      if (kind === 'image') label = TIFF_TEXT.has(x.tag) || TIFF_DNG.has(x.tag) || x.tag === TIFF_GPS ? 'EXIF' : TIFF_BLOB[x.tag] ?? null;
      else if (kind === 'exif') label = EXIF_PLAIN.has(x.tag) ? null : 'EXIF';
      if (label) {
        drop.add(n);
        kinds.add(label);
        if (!x.inline && x.ok) zero.push([x.off, x.off + x.size]);
        if (x.tag === TIFF_GPS) for (const p of numbers(x)) zeroIfd(p);
        continue;
      }
      if (!x.inline && x.ok) keep.push([x.off, x.off + x.size]);
      if (kind === 'plain') continue;
      data[x.tag] = x;
      const sub = x.tag === TIFF_EXIF && kind === 'image' ? 'exif' : x.tag === TIFF_SUBIFDS && kind === 'image' ? 'image'
        : x.tag === TIFF_INTEROP && kind === 'exif' ? 'plain' : null;
      let subs = sub ? numbers(x) : [];
      if (sub === 'image' && subs.some(isThumb)) {
        // SubIFDs without the thumbnails: the entry goes when none is left,
        // else it counts the rest, which move to the front of its array (or
        // into the entry, when they fit in 4 bytes). An IFD already read
        // (this one, say) leaves the list as well.
        const rest = [];
        for (const p of subs) {
          if (isThumb(p)) {
            zeroIfd(p, true, depth + 1);
            thumbs.add(p);
          } else if (p !== at && !walked(p)) rest.push(p);
        }
        kinds.add('thumbnail');
        subs = rest;
        if (!x.inline) writes.push([x.off, new Uint8Array(x.size)]);
        if (!rest.length) drop.add(n);
        else {
          const w = x.type === 3 ? 2 : 4;
          const bytes = rest.flatMap((p) => (w === 2 ? b16(p) : b32(p)));
          const e = at + 2 + n * 12;
          const value = bytes.length <= 4 ? [...bytes, 0, 0, 0, 0].slice(0, 4) : [...d.subarray(e + 8, e + 12)];
          patch.set(n, new Uint8Array([...d.subarray(e, e + 4), ...b32(rest.length), ...value]));
          if (bytes.length > 4) writes.push([x.off, new Uint8Array(bytes)]);
        }
      }
      if (sub) for (const p of subs) if (visit(p, sub, depth + 1) < 0) return -1;
    }
    // Strips, tiles or an old-style JPEG: the picture itself.
    for (const [o, c] of TIFF_PICTURE) {
      if (!data[o] || !data[c]) continue;
      const offs = numbers(data[o]);
      const lens = numbers(data[c]);
      offs.forEach((p, i) => keep.push([p, p + (lens[i] ?? 0)]));
    }
    ifds.push({ at, count, drop, patch });
    return u32(at + 2 + count * 12);
  };
  // A thumbnail in the chain (never IFD0), or one SubIFDs held too, is
  // skipped: the IFD before it gets the thumbnail's own next offset, or 0
  // when the chain comes back to a thumbnail it skipped or to an IFD it
  // already read, so the saved chain ends.
  const skipped = new Set();
  for (let at = u32(4), depth = 0; at; depth++) {
    if (depth > 0 && isThumb(at)) {
      let next = skipped.has(at) ? 0 : u32(at + 2 + u16(at) * 12);
      if (walked(next)) next = 0;
      skipped.add(at);
      zeroIfd(at, true);
      thumbs.add(at);
      kinds.add('thumbnail');
      ifds.findLast((x) => x.chain).next = new Uint8Array(b32(next));
      at = next;
    } else {
      at = visit(at, 'image', 0);
      if (ifds.length) ifds.at(-1).chain = true;
    }
    if (at < 0 || depth > 4096) return null;
  }
  if (budget < 0) return null;
  return { ifds, keep, zero, writes, kinds };
}

/** A classic TIFF that metaset cannot walk, and so neither reports nor cleans. */
export const isUnreadableTiff = (d) => pictureType(d) === 'tiff' && !isBigTiff(d) && walkTiff(d) === null;

export function tiffMetadata(d) {
  const w = walkTiff(d);
  return w ? [...w.kinds] : [];
}

export function stripTiff(d) {
  const w = walkTiff(d);
  if (!w || (!w.ifds.some((x) => x.drop.size || x.patch.size || x.next) && !w.writes.length)) return null;
  const out = new Uint8Array(d);
  // Bytes a kept entry, an IFD or the picture uses are never zeroed, even
  // when a dropped value claims to overlap them.
  // Each range adds 1 at its start and takes 1 off at its end, so many
  // dropped values that claim the same large range cost one pass, not one each.
  const kept = new Int32Array(d.length + 1);
  const gone = new Int32Array(d.length + 1);
  const mark = (m, ranges) => {
    for (const [a, b] of ranges) {
      const x = Math.min(a, d.length);
      const y = Math.min(b, d.length);
      if (x < y) {
        m[x]++;
        m[y]--;
      }
    }
  };
  mark(kept, w.keep);
  mark(gone, w.zero);
  for (let i = 0, k = 0, z = 0; i < d.length; i++) {
    k += kept[i];
    z += gone[i];
    if (z > 0 && k === 0) out[i] = 0;
  }
  for (const { at, count, drop, patch, next: skip } of w.ifds) {
    if (!drop.size && !patch.size && !skip) continue;
    const entries = [];
    for (let n = 0; n < count; n++) if (!drop.has(n)) entries.push(patch.get(n) ?? d.subarray(at + 2 + n * 12, at + 14 + n * 12));
    const n = entries.length;
    const end = at + 2 + count * 12 + 4;
    const next = skip ?? d.subarray(end - 4, end);
    out.fill(0, at, end);
    if (tiffOrder(d)) out.set([n & 0xff, n >> 8], at);
    else out.set([n >> 8, n & 0xff], at);
    entries.forEach((e, i) => out.set(e, at + 2 + i * 12));
    out.set(next, at + 2 + n * 12);
  }
  // SubIFDs arrays without their thumbnails.
  for (const [o, bytes] of w.writes) out.set(bytes, o);
  return out;
}

// ---------------------------------------------------------------- SVG

// Office (365 and 2019 on) keeps an inserted SVG as it is, next to a PNG it
// draws from it. Inkscape writes the drawing's file name and folders into
// the root element (sodipodi:docname, the older sodipodi:docbase, and
// sodipodi:absref and inkscape:export-filename, which can be full paths) and
// an RDF <metadata> block with the creator, rights and title; Illustrator
// puts XMP in <metadata> and, with "Preserve Illustrator Editing", its own
// copy of the drawing in <i:pgf>. None of it is drawn. Those elements and
// attributes go. A linked picture or link (href, xlink:href) to a file on
// the author's computer keeps its file name alone, as in Office: Inkscape
// writes the full path there when it can't write a relative one, the same
// path as in sodipodi:absref. They are reported as 'local links', apart
// from the 'file paths' that go, as the notes say what happens to each;
// comments (they name the app), the drawing and every other
// byte stay. The bytes are cut, not decoded and encoded again, so any
// encoding the file declares stays as it was. Prefixes are resolved by
// their namespace, so a file saved again by another app (with ns1:docname,
// say) is cleaned too; a prefix used without a declaration counts as the
// namespace Inkscape and Illustrator give it, and one declared through an
// entity of the DOCTYPE (Illustrator's xmlns:i="&ns_ai;") as its value.
const SODIPODI = 'http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd';
// Inkscape before 0.44 wrote the sodipodi namespace as one on its own site
// (0.40 with a space in it); Inkscape still reads both as sodipodi.
const SODIPODI_OLD = new Set(['http://inkscape.sourceforge.net/DTD/sodipodi-0.dtd', 'http://inkscape.sourceforge.net/DTD/s odipodi-0.dtd']);
const INKSCAPE = 'http://www.inkscape.org/namespaces/inkscape';
const ILLUSTRATOR = 'http://ns.adobe.com/AdobeIllustrator/10.0/';
const XLINK = 'http://www.w3.org/1999/xlink';
const SVG_PREFIXES = Object.assign(Object.create(null), { sodipodi: SODIPODI, inkscape: INKSCAPE, i: ILLUSTRATOR, xlink: XLINK });
const SVG_PATH_ATTRS = new Set([`${SODIPODI} docname`, `${SODIPODI} docbase`, `${SODIPODI} absref`, `${INKSCAPE} export-filename`]);
const SVG_ATTR = /\s+([^\s=/>"']+)\s*=\s*(?:"[^"]*"|'[^']*')/g;
// A general entity in a DOCTYPE's internal subset: its name and value.
const SVG_ENTITY = /<!ENTITY\s+([^\s%"'>]+)\s+(?:"([^"]*)"|'([^']*)')\s*>/g;
// Comments, CDATA, processing instructions, the DOCTYPE (with its internal
// subset) and tags, whose attribute values may hold '>'.
const SVG_TOKEN = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<!DOCTYPE(?:[^>[]|\[[\s\S]*?\])*>|<(\/?)([^\s/>!?]+)(?:[^>"']|"[^"]*"|'[^']*')*>/g;

// One character per byte, so string offsets are byte offsets.
const bytesText = (d) => {
  let s = '';
  for (let i = 0; i < d.length; i += 0x8000) s += String.fromCharCode(...d.subarray(i, i + 0x8000));
  return s;
};

// The ranges that go: { cuts: [[start, end, kind]] } or null when it is not
// an SVG we can walk (no <svg> root, or an element left open).
function walkSvg(d) {
  if (!(d instanceof Uint8Array)) return null;
  const s = bytesText(d);
  const cuts = [];
  let root = null;
  let open = null; // { name, start, depth } of an element that goes
  // prefix -> its namespaces, innermost last; and per open element, the
  // prefixes it declared. A lookup costs the same however deep the element.
  const bound = new Map(Object.entries(SVG_PREFIXES).map(([p, u]) => [p, [u]]));
  const scope = [];
  SVG_TOKEN.lastIndex = 0;
  // Entities the DOCTYPE declares: Illustrator binds its prefixes through
  // them (xmlns:i="&ns_ai;"). The first declaration of a name counts.
  const entities = new Map();
  const expand = (v) => v.replace(/&([^\s&;#]+);/g, (e, n) => entities.get(n) ?? e);
  for (let m; (m = SVG_TOKEN.exec(s));) {
    const [tag, slash, name] = m;
    if (tag.startsWith('<!DOCTYPE')) {
      for (const e of tag.matchAll(SVG_ENTITY)) if (!entities.has(e[1])) entities.set(e[1], e[2] ?? e[3]);
    }
    if (!name) continue;
    const end = m.index + tag.length;
    const empty = !slash && tag.endsWith('/>');
    if (open) {
      if (name === open.name && !empty) open.depth += slash ? -1 : 1;
      if (open.depth === 0) {
        if (/\S/.test(s.slice(open.inner, m.index))) cuts.push([open.start, end, open.kind]);
        open = null;
      }
      continue;
    }
    if (slash) {
      for (const p of scope.pop() ?? []) bound.get(p).pop();
      continue;
    }
    const from = m.index + 1 + name.length;
    const attrs = [...s.slice(from, end).matchAll(SVG_ATTR)];
    const declared = [];
    for (const a of attrs) {
      if (!a[1].startsWith('xmlns:')) continue;
      const p = a[1].slice(6);
      if (!bound.has(p)) bound.set(p, []);
      const u = expand(a[0].replace(/^[^=]*=\s*["']/, '').slice(0, -1));
      bound.get(p).push(SODIPODI_OLD.has(u) ? SODIPODI : u);
      declared.push(p);
    }
    const local = (q) => q.slice(q.indexOf(':') + 1);
    const uri = (q) => (q.includes(':') ? bound.get(q.slice(0, q.indexOf(':')))?.at(-1) ?? null : null);
    if (root === null) root = local(name);
    const kind = local(name) === 'metadata' ? 'SVG metadata' : uri(name) === ILLUSTRATOR && local(name) === 'pgf' ? 'Illustrator data' : null;
    if (kind) {
      if (!empty) open = { name, start: m.index, inner: end, depth: 1, kind };
      for (const p of declared) bound.get(p).pop();
      continue;
    }
    for (const a of attrs) {
      if (SVG_PATH_ATTRS.has(`${uri(a[1])} ${local(a[1])}`)) cuts.push([from + a.index, from + a.index + a[0].length, 'file paths']);
      else if (local(a[1]) === 'href' && (!a[1].includes(':') || uri(a[1]) === XLINK)) {
        // A link to a file on the author's computer: its file name alone.
        const start = from + a.index + a[0].search(/["']/) + 1;
        const stop = from + a.index + a[0].length - 1;
        const value = s.slice(start, stop);
        if (isLocalTarget(value.trim())) cuts.push([start, stop, 'local links', shortTarget(value.trim(), false)]);
      }
    }
    if (!empty) scope.push(declared);
    else for (const p of declared) bound.get(p).pop();
  }
  if (root !== 'svg' || open) return null;
  return { cuts };
}

export function svgMetadata(d) {
  const w = walkSvg(d);
  return w ? [...new Set(w.cuts.map(([, , k]) => k))] : [];
}

// What each local link in an SVG becomes, for the note: shortKind's 'file',
// 'folder' or 'dot', each once ([] when none, or not an SVG we can walk).
export function svgLinkKinds(d) {
  const w = walkSvg(d);
  return w ? [...new Set(w.cuts.filter(([, , k]) => k === 'local links').map(([a, b]) => shortKind(bytesText(d.subarray(a, b)).trim(), false)))] : [];
}

export function stripSvg(d) {
  const w = walkSvg(d);
  if (!w || !w.cuts.length) return null;
  const pieces = [];
  let p = 0;
  for (const [a, b, , put] of w.cuts) {
    pieces.push(d.subarray(p, a));
    if (put) pieces.push(Uint8Array.from(put, (c) => c.charCodeAt(0)));
    p = b;
  }
  pieces.push(d.subarray(p));
  return concat(pieces);
}

// ---------------------------------------------------------------- by signature

// 'jpeg', 'png', 'jpx', 'webp', 'gif', 'tiff', 'svg' or null, from the first 12
// bytes. 'svg' is any text that starts with '<' (after a UTF-8 byte order
// mark and spaces): svgMetadata and stripSvg check for the <svg> root.
export const pictureType = (d) => {
  if (!(d instanceof Uint8Array) || d.length < 8) return null;
  if (d[0] === 0xff && d[1] === 0xd8) return 'jpeg';
  if (PNG_SIG.every((b, i) => d[i] === b)) return 'png';
  if (latin(d, 4, 4) === 'jP  ') return 'jpx';
  if (d.length >= 12 && latin(d, 0, 4) === 'RIFF' && latin(d, 8, 4) === 'WEBP') return 'webp';
  if (/^GIF8[79]a$/.test(latin(d, 0, 6))) return 'gif';
  if (/^(?:II[*+]\0|MM\0[*+])$/.test(latin(d, 0, 4))) return 'tiff';
  if (/^(?:\xef\xbb\xbf)?\s*<[?!a-zA-Z_]/.test(latin(d, 0, 12))) return 'svg';
  return null;
};
const BY = {
  jpeg: [jpegMetadata, stripJpeg], png: [pngMetadata, stripPng], jpx: [jpxMetadata, stripJpx], webp: [webpMetadata, stripWebp],
  gif: [gifMetadata, stripGif], svg: [svgMetadata, stripSvg], tiff: [tiffMetadata, stripTiff],
};
export const fileMetadata = (d) => (BY[pictureType(d)]?.[0](d) ?? []);
export const stripFile = (d) => (BY[pictureType(d)]?.[1](d) ?? null);

// ---------------------------------------------------------------- in a PDF

// 'jpeg', 'jpx' or null, from a stream's /Filter (names, already resolved).
// Only a lone image filter: data under another filter would need re-encoding.
export function imageCodec(filters) {
  const f = Array.isArray(filters) ? filters : [filters];
  if (f.length !== 1) return null;
  const name = f[0]?.name;
  if (name === 'DCTDecode' || name === 'DCT') return 'jpeg';
  if (name === 'JPXDecode') return 'jpx';
  return null;
}

export const imageDataMetadata = (codec, d) => (codec === 'jpeg' ? jpegMetadata(d) : codec === 'jpx' ? jpxMetadata(d) : []);
export const stripImageData = (codec, d) => (codec === 'jpeg' ? stripJpeg(d) : codec === 'jpx' ? stripJpx(d) : null);
