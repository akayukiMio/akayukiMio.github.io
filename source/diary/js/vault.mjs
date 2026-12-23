/*
 * 日记存档的客户端加密层。
 *
 * 设计原则：
 * - 私密日记的标题、日期、正文、标签等元信息全部放进 AES-GCM 密文里；
 * - 口令只用于在本机派生密钥，永远不会写入存档或离开浏览器；
 * - 存档文件可以公开托管，因为除「公开」日记外都只是密文。
 */

export const VAULT_VERSION = 1;
export const PBKDF2_ITERATIONS = 250000;
export const VAULT_LOCAL_KEY = 'sekai-diary-vault-v1';
export const SYNC_CONFIG_KEY = 'sekai-diary-sync-v1';
export const TOKEN_LOCAL_KEY = 'sekai-diary-github-token-v1';
// 旧版本的会话级 Token 键，仅用于把已有 Token 迁移到本机配置。
export const TOKEN_SESSION_KEY = 'sekai-diary-github-token';

export const MOOD_OPTIONS = [
  '平静', '雀跃', '开心', '想念', '疲惫', '低落', '生气', '混沌'
];

export const WEATHER_OPTIONS = [
  '晴', '阴', '雨', '雪', '风', '雾', '夜', '室内'
];

const VERIFIER_TEXT = 'sekai-no-owari/diary-vault/v1';
const encoder = new TextEncoder();
const decoder = new TextDecoder();
const BASE64_CHUNK = 0x8000;

function isRecord(value) {
  return Boolean(value) && typeof value === 'object' && !Array.isArray(value);
}

function bytesToBase64(bytes) {
  let binary = '';
  for (let offset = 0; offset < bytes.length; offset += BASE64_CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + BASE64_CHUNK));
  }
  return globalThis.btoa(binary);
}

function base64ToBytes(value) {
  const binary = globalThis.atob(value);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

function randomBytes(length) {
  const bytes = new Uint8Array(length);
  globalThis.crypto.getRandomValues(bytes);
  return bytes;
}

function makeId() {
  if (globalThis.crypto && typeof globalThis.crypto.randomUUID === 'function') {
    return globalThis.crypto.randomUUID();
  }
  return `entry-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
}

export function clampText(value, maxLength) {
  return String(value ?? '').slice(0, maxLength);
}

export function normalizeTags(input) {
  let list = [];
  if (Array.isArray(input)) {
    list = input;
  } else if (typeof input === 'string') {
    list = input.split(/[,，、;；\n]+/);
  }

  const seen = new Set();
  const tags = [];
  for (const item of list) {
    const tag = clampText(item, 24).trim();
    if (!tag || seen.has(tag)) continue;
    seen.add(tag);
    tags.push(tag);
    if (tags.length >= 12) break;
  }
  return tags;
}

export function todayString(date = new Date()) {
  const value = date instanceof Date ? date : new Date(date);
  const year = value.getFullYear();
  const month = String(value.getMonth() + 1).padStart(2, '0');
  const day = String(value.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function isValidDateString(value) {
  return typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value);
}

function toIso(value, fallback) {
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? fallback : date.toISOString();
}

/**
 * 将任意输入规整成可安全使用的日记条目。
 * forcedVisibility 用于按所在存储区（明文区 / 密文区）强制可见性。
 */
export function normalizeEntry(raw, forcedVisibility) {
  if (!isRecord(raw)) return null;

  const now = new Date().toISOString();
  const visibility = forcedVisibility === 'public' || forcedVisibility === 'private'
    ? forcedVisibility
    : raw.visibility === 'public' ? 'public' : 'private';

  return {
    id: typeof raw.id === 'string' && raw.id.trim() ? clampText(raw.id.trim(), 80) : makeId(),
    title: clampText(raw.title ?? '', 120).trim(),
    date: isValidDateString(raw.date) ? raw.date : todayString(),
    createdAt: toIso(raw.createdAt, now),
    updatedAt: toIso(raw.updatedAt, now),
    visibility,
    body: String(raw.body ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n'),
    tags: normalizeTags(raw.tags),
    mood: clampText(raw.mood ?? '', 20).trim(),
    weather: clampText(raw.weather ?? '', 20).trim(),
    pinned: raw.pinned === true
  };
}

/**
 * 只有标题、正文、标签、心情、天气全部为空的条目才算空白条目。
 * 空白条目不会进入存档、上传队列或展示列表。
 */
export function entryHasContent(entry) {
  if (!entry) return false;
  return Boolean(
    String(entry.title ?? '').trim()
    || String(entry.body ?? '').trim()
    || (Array.isArray(entry.tags) && entry.tags.length > 0)
    || String(entry.mood ?? '').trim()
    || String(entry.weather ?? '').trim()
  );
}

export function createEntry(overrides = {}) {
  const now = new Date().toISOString();
  return normalizeEntry({
    id: makeId(),
    title: '',
    date: todayString(),
    createdAt: now,
    updatedAt: now,
    visibility: 'private',
    body: '',
    tags: [],
    mood: '',
    weather: '',
    pinned: false,
    ...overrides
  });
}

export function createEmptyVault() {
  return {
    version: VAULT_VERSION,
    updatedAt: new Date().toISOString(),
    salt: null,
    iterations: PBKDF2_ITERATIONS,
    verifier: null,
    publicEntries: [],
    privateBox: null
  };
}

function isCipherBox(value) {
  return isRecord(value)
    && typeof value.iv === 'string' && value.iv.length > 0
    && typeof value.data === 'string' && value.data.length > 0;
}

function normalizeCipherBox(value) {
  return isCipherBox(value) ? { iv: value.iv, data: value.data } : null;
}

function normalizePublicEntry(raw) {
  const entry = normalizeEntry(raw, 'public');
  if (!entry) return null;
  entry.visibility = 'public';
  return entry;
}

/**
 * 校验并规整存档结构。损坏的存档会在这里被拒绝，而不是被静默清空。
 */
export function normalizeVault(raw) {
  if (!isRecord(raw)) {
    throw new Error('日记存档格式不正确。');
  }

  const salt = typeof raw.salt === 'string' && raw.salt ? raw.salt : null;
  const verifier = normalizeCipherBox(raw.verifier);
  const privateBox = normalizeCipherBox(raw.privateBox);

  if (Boolean(salt) !== Boolean(verifier)) {
    throw new Error('日记存档的密钥信息不完整。');
  }

  if (privateBox && !salt) {
    throw new Error('私密日记缺少解锁信息，无法读取。');
  }

  let iterations = PBKDF2_ITERATIONS;
  if (raw.iterations !== undefined && raw.iterations !== null) {
    const value = Number(raw.iterations);
    if (!Number.isInteger(value) || value < 50000 || value > 1000000) {
      throw new Error('日记存档使用了不支持的密钥迭代次数。');
    }
    iterations = value;
  }

  const publicEntries = Array.isArray(raw.publicEntries)
    ? raw.publicEntries.map(normalizePublicEntry).filter((entry) => entry && entryHasContent(entry))
    : [];

  return {
    version: VAULT_VERSION,
    updatedAt: toIso(raw.updatedAt, new Date().toISOString()),
    salt,
    iterations,
    verifier,
    publicEntries,
    privateBox
  };
}

export function assertPassphrase(passphrase) {
  if (typeof passphrase !== 'string' || passphrase.length < 8) {
    throw new Error('口令至少需要 8 个字符。');
  }
}

async function deriveKey(passphrase, salt, iterations) {
  const material = await globalThis.crypto.subtle.importKey(
    'raw',
    encoder.encode(passphrase),
    'PBKDF2',
    false,
    ['deriveKey']
  );

  return globalThis.crypto.subtle.deriveKey(
    {
      name: 'PBKDF2',
      salt,
      iterations,
      hash: 'SHA-256'
    },
    material,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
}

async function encryptJson(key, value) {
  const iv = randomBytes(12);
  const plaintext = encoder.encode(JSON.stringify(value));
  const ciphertext = await globalThis.crypto.subtle.encrypt(
    { name: 'AES-GCM', iv },
    key,
    plaintext
  );
  return {
    iv: bytesToBase64(iv),
    data: bytesToBase64(new Uint8Array(ciphertext))
  };
}

async function decryptJson(key, box) {
  const plaintext = await globalThis.crypto.subtle.decrypt(
    { name: 'AES-GCM', iv: base64ToBytes(box.iv) },
    key,
    base64ToBytes(box.data)
  );
  return decoder.decode(plaintext);
}

async function makeVerifier(key) {
  const iv = randomBytes(12);
  const ciphertext = await globalThis.crypto.subtle.encrypt(
    { name: 'AES-GCM', iv },
    key,
    encoder.encode(VERIFIER_TEXT)
  );
  return {
    iv: bytesToBase64(iv),
    data: bytesToBase64(new Uint8Array(ciphertext))
  };
}

/**
 * 为一个尚未设置口令的存档创建密钥。返回新的存档与内存密钥。
 */
export async function initializeVault(vault, passphrase) {
  if (vault.verifier || vault.salt) {
    throw new Error('这个存档已经设置过口令。');
  }

  assertPassphrase(passphrase);

  const salt = randomBytes(16);
  const key = await deriveKey(passphrase, salt, PBKDF2_ITERATIONS);
  const verifier = await makeVerifier(key);

  return {
    vault: {
      ...vault,
      salt: bytesToBase64(salt),
      iterations: PBKDF2_ITERATIONS,
      verifier
    },
    key
  };
}

/**
 * 校验口令并派生内存密钥。口令错误或密文损坏都会抛错。
 */
export async function unlockVault(vault, passphrase) {
  if (!vault.salt || !vault.verifier) {
    throw new Error('这个存档还没有设置口令。');
  }
  if (typeof passphrase !== 'string' || !passphrase) {
    throw new Error('请输入口令。');
  }

  try {
    const key = await deriveKey(passphrase, base64ToBytes(vault.salt), vault.iterations);
    const text = await decryptJson(key, vault.verifier);
    if (text !== VERIFIER_TEXT) {
      throw new Error('口令不正确。');
    }
    return key;
  } catch {
    throw new Error('口令不正确，或存档已损坏。');
  }
}

/**
 * 解密私密条目。没有密文时返回空数组；有密文但没有密钥时报错。
 */
export async function decryptPrivateEntries(vault, key) {
  if (!vault.privateBox) return [];
  if (!key) {
    throw new Error('需要先解锁才能读取私密日记。');
  }

  try {
    const text = await decryptJson(key, vault.privateBox);
    const parsed = JSON.parse(text);
    if (!Array.isArray(parsed)) {
      throw new Error('私密数据格式不正确。');
    }
    return parsed
      .map((item) => normalizeEntry(item, 'private'))
      .filter((entry) => entry && entryHasContent(entry));
  } catch {
    throw new Error('无法解密私密日记，口令可能不正确，或数据已损坏。');
  }
}

/**
 * 将当前全部条目写回存档结构；私密条目整体加密，标题与标签不会泄露。
 */
export async function serializeVault(vault, entries, key) {
  const normalized = entries
    .map((entry) => normalizeEntry(entry))
    .filter((entry) => entry && entryHasContent(entry));
  const publicEntries = normalized
    .filter((entry) => entry.visibility !== 'private')
    .map((entry) => {
      entry.visibility = 'public';
      return entry;
    });
  const privateEntries = normalized
    .filter((entry) => entry.visibility === 'private')
    .map((entry) => {
      entry.visibility = 'private';
      return entry;
    });

  if (privateEntries.length > 0 && !key) {
    throw new Error('写入私密日记前需要先解锁。');
  }

  return {
    version: VAULT_VERSION,
    updatedAt: new Date().toISOString(),
    salt: vault.salt || null,
    iterations: vault.iterations || PBKDF2_ITERATIONS,
    verifier: vault.verifier || null,
    publicEntries,
    privateBox: privateEntries.length > 0 ? await encryptJson(key, privateEntries) : null
  };
}

/**
 * 更换口令并重新加密私密条目。已经解密的条目由调用方传入。
 */
export async function rekeyVault(vault, entries, newPassphrase) {
  assertPassphrase(newPassphrase);

  const salt = randomBytes(16);
  const key = await deriveKey(newPassphrase, salt, PBKDF2_ITERATIONS);
  const verifier = await makeVerifier(key);
  const nextVault = await serializeVault({
    ...vault,
    salt: bytesToBase64(salt),
    iterations: PBKDF2_ITERATIONS,
    verifier
  }, entries, key);

  return { vault: nextVault, key };
}

export function mergeEntries(publicEntries, privateEntries) {
  return [
    ...publicEntries.map((entry) => ({ ...entry, visibility: 'public' })),
    ...privateEntries.map((entry) => ({ ...entry, visibility: 'private' }))
  ];
}

export function sortEntries(entries) {
  return [...entries].sort((left, right) => {
    if (left.pinned !== right.pinned) return left.pinned ? -1 : 1;
    if (left.date !== right.date) return left.date < right.date ? 1 : -1;
    return left.updatedAt < right.updatedAt ? 1 : -1;
  });
}

export function splitEntries(entries) {
  const publicEntries = [];
  const privateEntries = [];
  for (const entry of entries) {
    if (entry.visibility === 'private') privateEntries.push(entry);
    else publicEntries.push(entry);
  }
  return { publicEntries, privateEntries };
}

export function collectTags(entries) {
  const counts = new Map();
  for (const entry of entries) {
    for (const tag of entry.tags || []) {
      counts.set(tag, (counts.get(tag) || 0) + 1);
    }
  }
  return [...counts.entries()]
    .sort((left, right) => right[1] - left[1] || left[0].localeCompare(right[0], 'zh-CN'))
    .map(([name, count]) => ({ name, count }));
}

export function collectYears(entries) {
  return [...new Set(entries.map((entry) => entry.date.slice(0, 4)))]
    .filter(Boolean)
    .sort((left, right) => right.localeCompare(left));
}
