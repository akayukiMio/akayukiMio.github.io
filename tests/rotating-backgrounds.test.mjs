import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { collectRotatingBackgroundImages } = require('../scripts/rotating-backgrounds.js');

test('rotating background scanner picks up new images automatically', () => {
  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'diary-bg-'));

  try {
    const folder = path.join(tempDir, 'img', '轮换背景');
    const nested = path.join(folder, '子目录');
    fs.mkdirSync(nested, { recursive: true });

    fs.writeFileSync(path.join(folder, 'b.JPG'), '');
    fs.writeFileSync(path.join(folder, 'a.webp'), '');
    fs.writeFileSync(path.join(folder, '说明.txt'), '');
    fs.writeFileSync(path.join(folder, '.hidden.png'), '');
    fs.writeFileSync(path.join(nested, 'c.png'), '');
    fs.writeFileSync(path.join(nested, 'd.avif'), '');

    const images = collectRotatingBackgroundImages(tempDir);
    const expected = [
      '/img/轮换背景/a.webp',
      '/img/轮换背景/b.JPG',
      '/img/轮换背景/子目录/c.png',
      '/img/轮换背景/子目录/d.avif'
    ].sort((left, right) => left.localeCompare(right, 'zh-CN'));

    assert.deepEqual(images, expected);
    assert.equal(images.some((item) => item.endsWith('.txt')), false);
    assert.equal(images.some((item) => item.includes('.hidden')), false);
  } finally {
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
});

test('rotating background scanner returns an empty list when the folder is missing', () => {
  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'diary-bg-empty-'));
  try {
    assert.deepEqual(collectRotatingBackgroundImages(tempDir), []);
  } finally {
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
});
