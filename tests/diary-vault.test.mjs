import test from 'node:test';
import assert from 'node:assert/strict';

import {
  createEmptyVault,
  createEntry,
  normalizeVault,
  normalizeEntry,
  normalizeTags,
  initializeVault,
  unlockVault,
  decryptPrivateEntries,
  serializeVault,
  rekeyVault,
  mergeEntries,
  sortEntries,
  entryHasContent
} from '../source/diary/js/vault.mjs';

const PASSPHRASE = 'correct horse battery staple';

test('private entries are encrypted and their metadata is not in the vault text', async () => {
  const empty = createEmptyVault();
  const { vault, key } = await initializeVault(empty, PASSPHRASE);
  const entries = [
    createEntry({
      title: '可以被读到的一页',
      body: '这是一篇公开日记。',
      visibility: 'public',
      date: '2026-12-20',
      tags: ['公开']
    }),
    createEntry({
      title: '只属于夜晚的一页',
      body: 'secret body that must stay encrypted',
      visibility: 'private',
      date: '2026-12-21',
      tags: ['夜晚', '秘密']
    })
  ];

  const serialized = await serializeVault(vault, entries, key);
  assert.equal(serialized.publicEntries.length, 1);
  assert.equal(serialized.publicEntries[0].title, '可以被读到的一页');
  assert.ok(serialized.privateBox);
  assert.equal(serialized.publicEntries.some((entry) => entry.visibility === 'private'), false);

  const raw = JSON.stringify(serialized);
  assert.equal(raw.includes('只属于夜晚的一页'), false);
  assert.equal(raw.includes('secret body'), false);
  assert.equal(raw.includes('秘密'), false);
  assert.equal(raw.includes('夜晚'), false);

  const restored = normalizeVault(JSON.parse(raw));
  const restoredKey = await unlockVault(restored, PASSPHRASE);
  const privateEntries = await decryptPrivateEntries(restored, restoredKey);
  assert.equal(privateEntries.length, 1);
  assert.equal(privateEntries[0].title, '只属于夜晚的一页');
  assert.equal(privateEntries[0].visibility, 'private');
  assert.deepEqual(privateEntries[0].tags, ['夜晚', '秘密']);

  const merged = sortEntries(mergeEntries(restored.publicEntries, privateEntries));
  assert.deepEqual(merged.map((entry) => entry.title), ['只属于夜晚的一页', '可以被读到的一页']);
});

test('unlock rejects a wrong passphrase and accepts the right one', async () => {
  const { vault } = await initializeVault(createEmptyVault(), PASSPHRASE);
  await assert.rejects(() => unlockVault(vault, 'wrong passphrase'), /口令不正确/);
  const key = await unlockVault(vault, PASSPHRASE);
  assert.ok(key);
});

test('changing the passphrase re-encrypts private entries', async () => {
  const { vault, key } = await initializeVault(createEmptyVault(), PASSPHRASE);
  const entries = [
    createEntry({ title: '秘密', body: 'private text', visibility: 'private' })
  ];
  const serialized = await serializeVault(vault, entries, key);
  const rekeyed = await rekeyVault(serialized, entries, 'a brand new passphrase');

  await assert.rejects(() => unlockVault(rekeyed.vault, PASSPHRASE), /口令不正确/);
  const newKey = await unlockVault(rekeyed.vault, 'a brand new passphrase');
  const privateEntries = await decryptPrivateEntries(rekeyed.vault, newKey);
  assert.equal(privateEntries[0].body, 'private text');
  assert.equal(JSON.stringify(rekeyed.vault).includes('private text'), false);
});

test('public-only vaults do not need a private box', async () => {
  const { vault, key } = await initializeVault(createEmptyVault(), PASSPHRASE);
  const entries = [
    createEntry({ title: '公开', body: 'hello', visibility: 'public' })
  ];
  const serialized = await serializeVault(vault, entries, key);
  assert.equal(serialized.privateBox, null);
  assert.equal(serialized.publicEntries.length, 1);
  assert.deepEqual(await decryptPrivateEntries(serialized, key), []);
});

test('serializing a private entry requires an unlocked key', async () => {
  const { vault } = await initializeVault(createEmptyVault(), PASSPHRASE);
  await assert.rejects(
    () => serializeVault(vault, [createEntry({ title: '秘密', visibility: 'private' })], null),
    /需要先解锁/
  );
});

test('normalizeVault rejects inconsistent key metadata', () => {
  assert.throws(
    () => normalizeVault({ version: 1, salt: 'abc', verifier: null, publicEntries: [], privateBox: null }),
    /密钥信息不完整/
  );
  assert.throws(
    () => normalizeVault({ version: 1, salt: null, verifier: null, publicEntries: [], privateBox: { iv: 'a', data: 'b' } }),
    /缺少解锁信息/
  );
});

test('entry normalization keeps defaults safe and strips unknown fields', () => {
  const entry = normalizeEntry({
    title: ' 测试 ',
    body: 'line1\r\nline2',
    tags: ['a', 'a', ' b '],
    visibility: 'whatever',
    script: '<script>'
  });

  assert.equal(entry.title, '测试');
  assert.equal(entry.body, 'line1\nline2');
  assert.deepEqual(entry.tags, ['a', 'b']);
  assert.equal(entry.visibility, 'private');
  assert.equal('script' in entry, false);
});

test('normalizeTags trims, deduplicates, and caps tags', () => {
  assert.deepEqual(normalizeTags('夜晚，散步, 夜晚；风'), ['夜晚', '散步', '风']);
  assert.equal(normalizeTags(Array.from({ length: 20 }, (_, index) => `tag-${index}`)).length, 12);
});

test('initializeVault requires a passphrase of at least eight characters', async () => {
  await assert.rejects(() => initializeVault(createEmptyVault(), 'short'), /至少需要 8 个字符/);
});

test('completely blank entries are not serialized or shown', async () => {
  const { vault, key } = await initializeVault(createEmptyVault(), PASSPHRASE);
  const blank = createEntry({ visibility: 'public' });
  const untitledWithBody = createEntry({ body: '只有正文的日记。', visibility: 'public' });
  const serialized = await serializeVault(vault, [blank, untitledWithBody], key);

  assert.equal(serialized.publicEntries.length, 1);
  assert.equal(serialized.publicEntries[0].title, '');
  assert.equal(serialized.publicEntries[0].body, '只有正文的日记。');
  assert.equal(entryHasContent(blank), false);
  assert.equal(entryHasContent(untitledWithBody), true);

  const normalized = normalizeVault({
    version: 1,
    updatedAt: new Date().toISOString(),
    salt: null,
    verifier: null,
    publicEntries: [blank],
    privateBox: null
  });
  assert.equal(normalized.publicEntries.length, 0);
});

test('a public entry cannot smuggle itself into the public vault as private', async () => {
  const { vault, key } = await initializeVault(createEmptyVault(), PASSPHRASE);
  const serialized = await serializeVault(vault, [
    { ...createEntry({ title: 'x', visibility: 'private' }), visibility: 'private' }
  ], key);
  assert.equal(serialized.publicEntries.length, 0);
  assert.ok(serialized.privateBox);
});
