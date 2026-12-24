// Paths on the author's computer or network in links: which targets are
// one, how to show them, and the file name alone that "Remove everything"
// leaves in their place. Office, OpenDocument and PDF links alike.

// An external link target that is a path on the author's computer or
// network: file: URLs, drive letters, \\server\share, a Mac or Linux home
// folder or volume, a drive as Cygwin mounts it (/cygdrive/c/), ~/...
export const LOCAL_TARGET = /^(?:file:|[A-Za-z]:[\\/]|\\\\|\/(?:Users|home|Volumes|private|mnt|media|tmp|var|cygdrive\/[A-Za-z])\/|~[\\/])/i;
// Office for Mac (2011 and older, and files they saved) writes classic Mac
// paths with colons: "Macintosh HD:Users:jdoe:Desktop:list.xlsx", sometimes
// as file:///Macintosh%20HD:... A volume name, then a top folder of the
// disk and two more names, or a volume name with a space and at least two
// colons; no slashes. (mailto:jdoe@example.com or urn:Users:x has neither.)
const HFS_PATH = /^(?:[^:\\/\s]+:(?:Users|Applications|Library|System|Volumes|Shared|private):[^:\\/]+:|[^:\\/\s]+(?:\s+[^:\\/\s]+)+:[^\\/]*:)[^\\/]*$/i;
export const unpercent = (t) => {
  try {
    return decodeURIComponent(t);
  } catch {
    return t;
  }
};
export const isHfsPath = (t) => HFS_PATH.test(unpercent(t).replace(/^file:(?:\/\/localhost)?\/*/i, ''));
export const isLocalTarget = (t) => LOCAL_TARGET.test(t) || isHfsPath(t) || (!/^[a-z][a-z0-9+.-]*:/i.test(t) && /(?:^|[\\/])(?:Users|Documents and Settings)[\\/]/i.test(t));

// For the note: the path as a person would write it.
export function showTarget(t) {
  let s = t;
  try {
    s = decodeURIComponent(s);
  } catch {
    // keep as is
  }
  if (isHfsPath(s)) return s.replace(/^file:(?:\/\/localhost)?\/*/i, '');
  // Office writes a network share as file:///\\server\share\...
  return s.replace(/^file:\/\/localhost\//i, 'file:///').replace(/^file:\/\/\/(?=[A-Za-z]:|\\\\)/i, '').replace(/^file:\/\/\//i, '/').replace(/^file:\/\//i, '\\\\').replace(/^file:/i, '');
}

// A home root: the folder that holds each user's home folder.
const HOME_ROOT = /^(?:Users|home|Documents and Settings)$/i;
// What can come before a home root at the top of a path: file: and
// localhost, then a drive (C:, C%3A, C| in old file: URLs, or C alone as a
// PDF writes it: /C/Users/..., or as WSL and Cygwin mount it: /mnt/c,
// /cygdrive/c), a Mac volume (/Volumes/Macintosh HD), or only steps in
// place or up, after a drive (C:/../Users/...) or in a relative link
// (../Users/...). On a server (\\server, //server, file://server) the
// home root is the share itself or sits on the drive's admin share:
// \\server\Users\jdoe, \\server\C$\Users\jdoe; under another share
// (\\server\clients\jdoe) the last part is not taken for a home folder.
// Windows reaches a WSL distro's own files as a server named wsl$ or
// wsl.localhost whose share is the distro (\\wsl$\Ubuntu\home\jdoe), and
// WSL mounts a disk under /mnt/wsl/<disk> as a Mac does under /Volumes.
const URL_TOP = /^(?:file:|localhost)$/i;
const DRIVE = /^[A-Za-z](?::|%3A|\||\$)?$/i;
const MOUNT = /^(?:mnt|cygdrive)$/i;
const WSL_HOST = /^wsl(?:\$|\.localhost)$/i;
const isTop = (top, server) => {
  const rest = [...top];
  while (rest.length && URL_TOP.test(rest[0])) rest.shift();
  if (server && WSL_HOST.test(rest.shift() ?? '')) rest.shift();
  if (rest.length === 2 && /^Volumes$/i.test(rest[0])) return true;
  if (rest.length === 3 && /^mnt$/i.test(rest[0]) && /^wsl$/i.test(rest[1])) return true;
  if (rest.length >= 2 && MOUNT.test(rest[0]) && /^[A-Za-z]$/.test(rest[1])) rest.splice(0, 2);
  else if (rest.length && DRIVE.test(rest[0])) rest.shift();
  return rest.every((n) => n === '.' || n === '..');
};
// A folder whose name is the user's: the path ends in a separator, or its
// last part sits right under a home root at the top (C:\Users\jdoe,
// /home/jdoe). parts: the path cut at its separators, empty parts kept.
// A server comes first after two separators (\\server), or after file: and
// one, three or four (file://server, file:////server, file:///\\server).
const isFolder = (parts, hfs) => {
  if (parts.length > 1 && parts.at(-1) === '') return true;
  const names = parts.filter(Boolean);
  const top = names.slice(0, -2);
  const url = /^file:$/i.test(parts[0]) ? 1 : 0;
  let n = 0;
  while (parts[url + n] === '') n++;
  const host = parts[url + n] ?? '';
  const server = !hfs && (url ? n > 0 && n !== 2 : n >= 2) && !URL_TOP.test(host) && !DRIVE.test(host);
  return names.length >= 2 && HOME_ROOT.test(names.at(-2)) && (hfs ? top.length === 1 : isTop(top, server));
};

// The file name alone (and any #fragment): Word and Excel look for it next to
// the document, as for any relative link. A picture's path has no fragment
// (fragment false): a '#' there is part of a folder or file name. A link to
// a folder (one that ends in a separator, or a home folder alone) has no
// file name, and its last part is often the user's: it shortens to ".", the
// folder the document is in, as a link with no name that can be kept does.
export function shortTarget(t, fragment = true) {
  const hash = fragment ? t.indexOf('#') : -1;
  const path = hash >= 0 ? t.slice(0, hash) : t;
  // Separators can be percent-escaped (file:///%5C%5Csrv%5Cshare%5Cx.xlsx,
  // C%3A%2FUsers%2F...): cut as if decoded, but keep the name's own escaping
  // (My%20File.xlsx) so the link still resolves. Only a file: URL escapes:
  // in a plain path (C:\..., \\server\...) a '%' is part of the name.
  const url = /^file:/i.test(path);
  const parts = path.split(url ? /[\\/]|%2F|%5C/i : /[\\/]/);
  let base = parts.filter(Boolean).pop() ?? '';
  let folder = isFolder(url ? parts.map(unpercent) : parts, false);
  if (/:|%3A/i.test(base) && isHfsPath(base)) {
    const hfs = base.split(url ? /:|%3A/i : /:/);
    base = hfs.filter(Boolean).pop() ?? '';
    folder ||= isFolder(url ? hfs.map(unpercent) : hfs, true);
  }
  if (folder) return `.${hash >= 0 ? t.slice(hash) : ''}`;
  // A linked object's source names its cells after a '!', as in
  // Book1.xlsx!Sheet1!R1C1:R4C4: a colon there is part of the range, the
  // last of them, and only as one colon between two cells.
  const names = (url ? unpercent(base) : base).split('!');
  const range = names.length > 1 ? names.pop() : '';
  const ok = names[0] && !names.some((n) => n.includes(':')) && /^(?:[^:]*|[^:]+:[^:]+)$/.test(range);
  return `${ok ? base : '.'}${hash >= 0 ? t.slice(hash) : ''}`;
}

// The workbook in brackets of a chart formula ([Book.xlsx]Sheet1): Excel
// can't read '[.]Sheet1'!$A$1, so where shortTarget leaves "." (a home
// folder alone, as in 'C:\Users\[jdoe]Sheet1'!$A$1), the last part of the
// path stays as its name ('[jdoe]Sheet1'!$A$1).
export function shortBook(t) {
  const s = shortTarget(t, false);
  if (s && s !== '.') return s;
  const url = /^file:/i.test(t);
  return t.split(url ? /[\\/:]|%2F|%5C|%3A/i : /[\\/:]/).filter(Boolean).pop() ?? s;
}

// For the note, what shortTarget leaves of a link: 'dot' when it becomes
// ".", 'file' when the name left has an extension, and 'folder' when it
// has none, as when a home folder under another share keeps its last part
// (\\server\clients\jdoe): a linked file nearly always has one. file:
// the path names a file whatever it looks like (a picture, a DDE topic, an
// attached file), so a name left is a file name.
export function shortKind(t, fragment = true, file = false) {
  const s = shortTarget(t, fragment);
  const hash = fragment ? s.indexOf('#') : -1;
  const name = hash >= 0 ? s.slice(0, hash) : s;
  if (name === '.') return 'dot';
  if (file) return 'file';
  const last = (/^file:/i.test(t) ? unpercent(name) : name).split('!')[0];
  return /[^.]\.[^.\s]+$/.test(last) ? 'file' : 'folder';
}

// The words after "shortens it" (or "them") for links of these kinds,
// true of each of them; q: the quotes around ".".
export function shortenedTo(kinds = [], q = ['"', '"']) {
  const file = kinds.includes('file');
  const folder = kinds.includes('folder');
  const names = file && folder ? 'the file or folder name' : folder ? 'the folder name' : file || !kinds.includes('dot') ? 'the file name' : '';
  const dot = kinds.includes('dot') ? `${q[0]}.${q[1]}, the folder the document is in` : '';
  return `to ${[names, dot].filter(Boolean).join(' or to ')}`;
}

// A link found in an Office or OpenDocument file, { target, picture, file }:
// a picture's path, and with file a DDE topic, a database or the workbook
// of a place in brackets, names a file and is shortened without a '#'
// part (fragment false), as the copy shortens it. linkKind: what the copy
// gets (shortKind's); linkPoints: what it points to, a file for those.
// book: a chart's workbook, which keeps a file name (see shortBook).
const namesFile = (l) => Boolean(l.picture || l.file);
export const linkKind = (l) => (l.book ? 'file' : shortKind(l.target, !namesFile(l), namesFile(l)));
export const linkPoints = (l) => (namesFile(l) ? 'file' : shortKind(l.target));

// For the note, what links of these kinds (shortKind's, or 'start' for the
// folder a PDF Launch action starts a program in) point to: "a file", "a
// folder" or "a file or folder", and "files", "folders" or "files or
// folders" for more than one (many). No kinds: a file, as before.
export function pointsTo(kinds = [], many = false) {
  const folder = kinds.some((k) => k !== 'file');
  const file = !folder || kinds.includes('file');
  if (many) return file && folder ? 'files or folders' : folder ? 'folders' : 'files';
  return file && folder ? 'a file or folder' : folder ? 'a folder' : 'a file';
}

// What "Remove everything" does to local links, after its name: "shortens
// it (or them, n > 1) to ...", true of each kind they shorten to, and
// "leaves out the folder a linked program starts in" for the starts
// folders of PDF Launch actions (/Win /D), which go rather than shorten.
// Only those: the second alone. After ".", the folder the document is in,
// a comma closes that aside before "and". q: the quotes around ".".
// bases: of the n, a PDF's base URL for links (/URI /Base) that is a
// local folder, which goes too ("leaves out the base URL").
export function removeAllDoes(n, kinds = [], starts = 0, q, bases = 0) {
  const m = n - bases;
  return [
    m > 0 && (kinds.length || !starts) && `shortens ${m === 1 ? 'it' : 'them'} ${shortenedTo(kinds, q)}`,
    starts && `leaves out ${starts === 1 ? 'the folder a linked program starts in' : 'the folders linked programs start in'}`,
    bases && `${starts ? '' : 'leaves out '}the base URL`,
  ].filter(Boolean).reduce((all, x, i) => `${all}${!i ? '' : i === 1 && kinds.includes('dot') ? ', and ' : ' and '}${x}`, '');
}
