// A linearized PDF ("Fast Web View") has two cross-reference sections in one
// revision: the first page's, near the start, which the last startxref names
// and whose /Prev points forward to the main one at the end. That pair is
// one revision, not an incremental update.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata } from '../src/pdf.js';

const pad = (n) => String(n).padStart(10, '0');

// The layout qpdf and Acrobat write: the linearization dictionary, the first
// page's table and trailer, the first page's objects, the other objects, the
// main table. updates: Info bodies appended as incremental updates, in order.
function linearized(updates = []) {
  let s = '%PDF-1.5\n%\xe2\xe3\xcf\xd3\n';
  const off = new Map();
  const obj = (num, body) => {
    off.set(num, s.length);
    s += `${num} 0 obj\n${body}\nendobj\n`;
  };
  obj(6, '<< /Linearized 1 /L 0000000000 /H [0 0] /O 3 /E 0 /N 1 /T 0000000000 >>');
  const firstAt = s.length;
  const firstTable = (prev) => `xref\n2 3\n${pad(off.get(2) ?? 0)} 00000 n \n${pad(off.get(3) ?? 0)} 00000 n \n${pad(off.get(4) ?? 0)} 00000 n \n6 1\n${pad(off.get(6))} 00000 n \n`
    + `trailer\n<< /Size 7 /Root 2 0 R /Info 5 0 R /Prev ${pad(prev)} >>\nstartxref\n0\n%%EOF\n`;
  s += firstTable(0); // the same length once the offsets are known
  obj(2, '<< /Type /Catalog /Pages 1 0 R >>');
  obj(3, '<< /Type /Page /Parent 1 0 R /MediaBox [0 0 100 100] /Contents 4 0 R >>');
  obj(4, '<< /Length 0 >>\nstream\n\nendstream');
  obj(1, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>');
  obj(5, '<< /Author (Ada Early) /Title (Plan) >>');
  const mainAt = s.length;
  s += `xref\n0 2\n0000000000 65535 f \n${pad(off.get(1))} 00000 n \n5 1\n${pad(off.get(5))} 00000 n \n`
    + `trailer\n<< /Size 7 >>\nstartxref\n${firstAt}\n%%EOF\n`;
  s = s.slice(0, firstAt) + firstTable(mainAt) + s.slice(firstAt + firstTable(0).length);
  let prev = firstAt;
  for (const body of updates) {
    obj(5, body);
    const at = s.length;
    s += `xref\n5 1\n${pad(off.get(5))} 00000 n \ntrailer\n<< /Size 7 /Root 2 0 R /Info 5 0 R /Prev ${prev} >>\nstartxref\n${at}\n%%EOF\n`;
    prev = at;
  }
  return new Uint8Array(Buffer.from(s, 'latin1'));
}

describe('revisions of a linearized PDF', () => {
  test('a linearized file that was never updated has one revision', () => {
    const meta = readMetadata(linearized());
    assert.equal(meta.info.Author, 'Ada Early');
    assert.equal(meta.pageCount, 1);
    assert.equal(meta.revisions, 1);
    assert.deepEqual(meta.older, []);
  });

  test('each incremental update after it counts once, and the older value is still found', () => {
    const one = readMetadata(linearized(['<< /Author (Bea Later) /Title (Plan) >>']));
    assert.equal(one.info.Author, 'Bea Later');
    assert.equal(one.revisions, 2);
    assert.deepEqual(one.older.map((o) => [o.key, o.raw]), [['Author', 'Ada Early']]);
    const two = readMetadata(linearized(['<< /Author (Bea Later) /Title (Plan) >>', '<< /Author (Cy Last) /Title (Plan) >>']));
    assert.equal(two.revisions, 3);
    assert.deepEqual(two.older.map((o) => o.raw).sort(), ['Ada Early', 'Bea Later']);
  });
});
