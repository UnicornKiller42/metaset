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
  return s.replace(/^file:\/\/localhost\//i, 'file:///').replace(/^file:\/\/\/(?=[A-Za-z]:)/i, '').replace(/^file:\/\/\//i, '/').replace(/^file:\/\//i, '\\\\').replace(/^file:/i, '');
}

// The file name alone (and any #fragment): Word and Excel look for it next to
// the document, as for any relative link. A picture's path has no fragment
// (fragment false): a '#' there is part of a folder or file name.
export function shortTarget(t, fragment = true) {
  const hash = fragment ? t.indexOf('#') : -1;
  const path = hash >= 0 ? t.slice(0, hash) : t;
  let base = path.split(/[\\/]/).filter(Boolean).pop() ?? '';
  if (base.includes(':') && isHfsPath(base)) base = base.split(':').filter(Boolean).pop() ?? '';
  return `${base && !base.includes(':') ? base : '.'}${hash >= 0 ? t.slice(hash) : ''}`;
}
