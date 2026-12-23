// Inkscape before 0.44 declared the sodipodi prefix with a namespace of its
// own site, http://inkscape.sourceforge.net/DTD/sodipodi-0.dtd (0.40 wrote it
// with a space, "s odipodi"), and Inkscape still reads both as sodipodi. Old
// drawings, such as many shared on the web, keep sodipodi:docbase (the
// folder, with the user name) and sodipodi:docname under it. Only the
// current namespace was looked for, so both stayed in the copy and no note
// named them; they now go as they do under the current one.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { svgMetadata, stripSvg } from '../src/image-meta.js';

const L = (s) => new Uint8Array(Buffer.from(s, 'latin1'));
const svg = (ns, paths) => '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
  + `<svg xmlns="http://www.w3.org/2000/svg" xmlns:sodipodi="${ns}" xmlns:inkscape="http://www.inkscape.org/namespaces/inkscape"`
  + ` width="10" height="10"${paths} inkscape:version="0.43"><sodipodi:namedview id="base" pagecolor="#ffffff"/>`
  + `<image width="1" height="1"${paths.includes('docbase') ? ' sodipodi:absref="C:\\Documents and Settings\\jdoe\\photo.png"' : ''}/></svg>`;
const PATHS = ' sodipodi:docbase="C:\\Documents and Settings\\jdoe\\My Documents" sodipodi:docname="jdoe-logo.svg"';

for (const ns of ['http://inkscape.sourceforge.net/DTD/sodipodi-0.dtd', 'http://inkscape.sourceforge.net/DTD/s odipodi-0.dtd']) {
  test(`docbase, docname and absref under ${ns} are reported and cut`, () => {
    const input = L(svg(ns, PATHS));
    assert.deepEqual(svgMetadata(input), ['file paths']);
    const out = Buffer.from(stripSvg(input)).toString('latin1');
    assert.equal(out, svg(ns, ''));
    assert.ok(!out.includes('jdoe'));
    assert.deepEqual(svgMetadata(L(out)), []);
  });
}

test('the same attributes under another namespace stay', () => {
  const input = L(svg('http://example.com/sodipodi-0.dtd', PATHS));
  assert.deepEqual(svgMetadata(input), []);
  assert.equal(stripSvg(input), null);
});
