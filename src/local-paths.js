// Paths on the author's computer or network in links: which targets are
// one, how to show them, and the file name alone that "Remove everything"
// leaves in their place. Office, OpenDocument and PDF links alike.

// An external link target that is a path on the author's computer or
// network: file: URLs, drive letters, \\server\share, a Mac or Linux home
// folder or volume, ~/...
export const LOCAL_TARGET = /^(?:file:|[A-Za-z]:[\\/]|\\\\|\/(?:Users|home|Volumes|private|mnt|media|tmp|var)\/|~[\\/])/i;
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

// The file name alone (and any #fragment): Word and Excel look for it next to
// the document, as for any relative link. A picture's path has no fragment
// (fragment false): a '#' there is part of a folder or file name.
export function shortTarget(t, fragment = true) {
  const hash = fragment ? t.indexOf('#') : -1;
  const path = hash >= 0 ? t.slice(0, hash) : t;
  // Separators can be percent-escaped (file:///%5C%5Csrv%5Cshare%5Cx.xlsx,
  // C%3A%2FUsers%2F...): cut as if decoded, but keep the name's own escaping
  // (My%20File.xlsx) so the link still resolves. Only a file: URL escapes:
  // in a plain path (C:\..., \\server\...) a '%' is part of the name.
  const url = /^file:/i.test(path);
  let base = path.split(url ? /[\\/]|%2F|%5C/i : /[\\/]/).filter(Boolean).pop() ?? '';
  if (/:|%3A/i.test(base) && isHfsPath(base)) base = base.split(url ? /:|%3A/i : /:/).filter(Boolean).pop() ?? '';
  // A linked object's source names its cells after a '!', as in
  // Book1.xlsx!Sheet1!R1C1:R4C4: a colon there is part of the range, the
  // last of them, and only as one colon between two cells.
  const names = (url ? unpercent(base) : base).split('!');
  const range = names.length > 1 ? names.pop() : '';
  const ok = names[0] && !names.some((n) => n.includes(':')) && /^(?:[^:]*|[^:]+:[^:]+)$/.test(range);
  return `${ok ? base : '.'}${hash >= 0 ? t.slice(hash) : ''}`;
}
