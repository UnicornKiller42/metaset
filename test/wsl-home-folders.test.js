// A home folder inside a WSL distro, as Windows reaches it: the distro's own
// files sit on a server named wsl$ or wsl.localhost whose share is the
// distro's name, so \\wsl$\Ubuntu\home\jdoe is a home folder alone as much
// as /home/jdoe is, and its last part is the user's name. A disk that WSL
// mounts sits under /mnt/wsl/<disk>, as one on a Mac under /Volumes/<disk>.
// Both now shorten to "."; the distro's name is not the user's and goes
// with the rest of the path, and a file or a deeper folder keeps its name.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { shortTarget } from '../src/local-paths.js';
import { svgMetadata, stripSvg } from '../src/image-meta.js';

describe('a home folder in a WSL distro', () => {
  test('each shortens to "."', () => {
    assert.equal(shortTarget('\\\\wsl$\\Ubuntu\\home\\jdoe'), '.');
    assert.equal(shortTarget('\\\\wsl.localhost\\Ubuntu\\home\\jdoe'), '.');
    assert.equal(shortTarget('\\\\WSL$\\Debian\\home\\jdoe\\'), '.');
    assert.equal(shortTarget('file://wsl$/Ubuntu/home/jdoe'), '.');
    assert.equal(shortTarget('file://wsl.localhost/Ubuntu/home/jdoe'), '.');
    assert.equal(shortTarget('//wsl.localhost/Ubuntu/home/jdoe'), '.');
    assert.equal(shortTarget('file:///\\\\wsl$\\Ubuntu\\home\\jdoe'), '.');
    assert.equal(shortTarget('file:///%5C%5Cwsl$%5CUbuntu%5Chome%5Cjdoe'), '.');
    assert.equal(shortTarget('\\\\wsl$\\Ubuntu\\mnt\\c\\Users\\jdoe'), '.');
    assert.equal(shortTarget('\\\\wsl$\\Ubuntu\\home\\jdoe#top'), '.#top');
    assert.equal(shortTarget('/mnt/wsl/PHYSICALDRIVE1p1/home/jdoe'), '.');
    assert.equal(shortTarget('file:///mnt/wsl/PHYSICALDRIVE1p1/home/jdoe'), '.');
  });

  test('a file, a deeper folder or another place keeps its name', () => {
    assert.equal(shortTarget('\\\\wsl$\\Ubuntu\\home\\jdoe\\notes.txt'), 'notes.txt');
    assert.equal(shortTarget('\\\\wsl.localhost\\Ubuntu\\home\\jdoe\\docs'), 'docs');
    assert.equal(shortTarget('\\\\wsl$\\Ubuntu\\root'), 'root');
    assert.equal(shortTarget('\\\\server\\Ubuntu\\home\\jdoe'), 'jdoe');
    assert.equal(shortTarget('/mnt/wsl/PHYSICALDRIVE1p1/home/jdoe/x.txt'), 'x.txt');
    assert.equal(shortTarget('/mnt/wsl/home/jdoe'), 'jdoe');
    assert.equal(shortTarget('/mnt/data/home/jdoe'), 'jdoe');
    assert.equal(shortTarget('/cygdrive/wsl/x/home/jdoe'), 'jdoe');
  });
});

describe('a WSL home folder in an SVG', () => {
  test('"Remove everything" leaves "."', () => {
    const svg = (a) => `<svg xmlns="http://www.w3.org/2000/svg"><a href="${a}"><rect width="1" height="1"/></a></svg>`;
    for (const link of ['\\\\wsl$\\Ubuntu\\home\\jdoe', '/mnt/wsl/PHYSICALDRIVE1p1/home/jdoe']) {
      const input = new Uint8Array(Buffer.from(svg(link), 'latin1'));
      assert.deepEqual(svgMetadata(input), ['local links']);
      assert.equal(Buffer.from(stripSvg(input)).toString('latin1'), svg('.'));
    }
  });
});
