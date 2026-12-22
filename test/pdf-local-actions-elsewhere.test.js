// A Launch, GoToR or ImportData action can sit elsewhere than in a link's
// or a bookmark's /A: in the document's open action (/OpenAction), in the
// actions of the document, a page or an annotation (/AA), or after another
// action (/Next). "Remove everything" already shortened their paths, since
// it looks at every action it copies, but the note never named them, so
// nothing told the reader that the file held a path such as
// C:\Users\jdoe\... Now the note counts and lists them too.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

const launch = (file) => `<< /S /Launch /F (C:\\\\Users\\\\jdoe\\\\${file}) >>`;
function pdf({ catalog = '', page = '', annot = null }) {
  const ps = pages(['Actions']).map(([n, b]) => (n === 3
    ? [n, b.replace('/Type /Page', `/Type /Page ${page}${annot ? ' /Annots [10 0 R]' : ''}`)]
    : [n, b]));
  return makePdf([{
    objects: [[1, `<< /Type /Catalog /Pages 2 0 R ${catalog} >>`], ...ps, ...(annot ? [[10, annot]] : [])],
    trailer: '/Root 1 0 R',
  }]);
}
const find = (bytes) => readMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

const CASES = {
  'the open action': pdf({ catalog: `/OpenAction ${launch('open.txt')}` }),
  'a document action': pdf({ catalog: `/AA << /WC ${launch('close.txt')} >>` }),
  'a page action': pdf({ page: `/AA << /O ${launch('page.txt')} >>` }),
  "an annotation's action": pdf({ annot: `<< /Type /Annot /Subtype /Widget /Rect [0 0 10 10] /AA << /U ${launch('widget.txt')} >> >>` }),
  'an action after a web link': pdf({ annot: `<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (https://example.com/) /Next [${launch('next.txt')}] >> >>` }),
};

for (const [where, bytes] of Object.entries(CASES)) {
  test(`a local path in ${where} is reported and Remove everything shortens it`, () => {
    const w = find(bytes);
    assert.ok(w, 'a local-file-links note');
    assert.equal(w.count, 1);
    assert.equal(w.targets.length, 1);
    assert.match(w.targets[0], /^C:\\Users\\jdoe\\\w+\.txt$/);
    const out = writeMetadata(bytes, { removeAll: true });
    assert.doesNotMatch(Buffer.from(out).toString('latin1'), /jdoe/);
    assert.equal(find(out), undefined);
  });
}

test('an action reached twice is counted once', () => {
  const bytes = pdf({
    catalog: `/OpenAction 11 0 R /AA << /WC 11 0 R >>`,
    annot: '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A 11 0 R >>',
  });
  const both = makePdf([{
    objects: [...readBackObjects(bytes), [11, launch('once.txt')]],
    trailer: '/Root 1 0 R',
  }]);
  assert.equal(find(both).count, 1);
});

// The objects of a test PDF made by pdf(), to add one more.
function readBackObjects(bytes) {
  const text = Buffer.from(bytes).toString('latin1');
  return [...text.matchAll(/(\d+) 0 obj\n([\s\S]*?)\nendobj/g)].map((m) => [Number(m[1]), m[2]]);
}
