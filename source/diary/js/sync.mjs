/*
 * 可选的 GitHub 云端同步。
 *
 * - 不需要任何自建后端；
 * - 推送时使用仅限本仓库 Contents 读写的 Fine-grained Token；
 * - Token 由界面层保存在 sessionStorage，模块本身不落盘、不拼进 URL。
 */

export const DEFAULT_SYNC_CONFIG = {
  owner: 'akayukiMio',
  repo: 'akayukiMio.github.io',
  branch: 'main',
  path: 'source/diary/vault.json'
};

const API_ROOT = 'https://api.github.com';
const encoder = new TextEncoder();
const decoder = new TextDecoder();

export class SyncError extends Error {
  constructor(message, status = 0) {
    super(message);
    this.name = 'SyncError';
    this.status = status;
  }
}

function base64ToBytes(value) {
  const binary = globalThis.atob(String(value).replace(/\s+/g, ''));
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

function bytesToBase64(bytes) {
  let binary = '';
  const chunk = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunk) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunk));
  }
  return globalThis.btoa(binary);
}

function ensureSegment(value, label) {
  if (typeof value !== 'string' || !/^[A-Za-z0-9_.-]+$/.test(value)) {
    throw new SyncError(`${label} 格式不正确。`);
  }
  return value;
}

function ensurePath(value) {
  if (typeof value !== 'string') throw new SyncError('文件路径格式不正确。');
  const path = value.trim().replace(/^\/+/, '');
  if (!path || path.split('/').some((part) => !part || part === '.' || part === '..')) {
    throw new SyncError('文件路径格式不正确。');
  }
  return path;
}

export function normalizeSyncConfig(input = {}) {
  return {
    owner: ensureSegment(String(input.owner ?? DEFAULT_SYNC_CONFIG.owner).trim(), '仓库所有者'),
    repo: ensureSegment(String(input.repo ?? DEFAULT_SYNC_CONFIG.repo).trim(), '仓库名'),
    branch: String(input.branch || DEFAULT_SYNC_CONFIG.branch).trim() || DEFAULT_SYNC_CONFIG.branch,
    path: ensurePath(input.path ?? DEFAULT_SYNC_CONFIG.path)
  };
}

/**
 * 允许用户直接粘贴仓库地址：https://github.com/owner/repo
 */
export function parseRepoInput(value) {
  const input = String(value ?? '').trim();
  if (!input) return null;

  const match = input.match(/github\.com[/:]([^/\s]+)\/([^/\s#?]+?)(?:\.git)?(?:[/#?].*)?$/i);
  if (match) {
    return `${match[1]}/${match[2]}`;
  }

  if (/^[A-Za-z0-9_.-]+\/[A-Za-z0-9_.-]+$/.test(input)) return input;
  return null;
}

function authHeaders(token) {
  const headers = {
    Accept: 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28'
  };
  if (token) headers.Authorization = `Bearer ${token}`;
  return headers;
}

function contentsUrl(config) {
  const { owner, repo, path } = config;
  const encodedPath = path.split('/').map(encodeURIComponent).join('/');
  return `${API_ROOT}/repos/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/contents/${encodedPath}`;
}

function friendlyStatus(status) {
  if (status === 401) return 'GitHub Token 无效或已经过期。';
  if (status === 403) return 'Token 没有这个仓库的 Contents 读写权限，或已触发 GitHub 速率限制。';
  if (status === 404) return '找不到仓库、分支或存档文件。请检查设置。';
  if (status === 409) return '云端文件刚刚发生变化，请先拉取后再推送。';
  if (status === 422) return 'GitHub 拒绝了这次提交，请检查分支名与文件路径。';
  return 'GitHub 请求失败，请稍后再试。';
}

async function apiJson(url, options) {
  let response;
  try {
    response = await fetch(url, options);
  } catch {
    throw new SyncError('网络连接失败，暂时无法访问 GitHub。');
  }

  if (response.status === 404) return { missing: true };

  let payload = null;
  try {
    payload = await response.json();
  } catch {
    payload = null;
  }

  if (!response.ok) {
    const detail = payload && payload.message ? `（${payload.message}）` : '';
    throw new SyncError(`${friendlyStatus(response.status)}${detail}`, response.status);
  }

  return { missing: false, data: payload };
}

/**
 * 读取当前站点上的公开存档。只用于展示与没有 Token 时的拉取。
 */
export async function fetchSiteVault() {
  let url;
  try {
    url = new URL('../vault.json', import.meta.url);
    url.searchParams.set('t', String(Date.now()));
  } catch {
    throw new SyncError('无法定位日记存档地址。');
  }

  let response;
  try {
    response = await fetch(url, { cache: 'no-store' });
  } catch {
    throw new SyncError('网络连接失败，无法读取站点上的日记存档。');
  }

  if (response.status === 404) return null;
  if (!response.ok) throw new SyncError('站点上的日记存档暂时无法读取。', response.status);

  return {
    text: await response.text(),
    sha: null,
    source: 'site'
  };
}

/**
 * 使用 Token 通过 Contents API 读取云端存档，返回内容与后续提交所需的 sha。
 */
export async function fetchRemoteVault(config, token) {
  if (!token) return fetchSiteVault();

  const url = new URL(contentsUrl(config));
  url.searchParams.set('ref', config.branch);
  const result = await apiJson(url.toString(), {
    method: 'GET',
    headers: authHeaders(token),
    cache: 'no-store'
  });

  if (result.missing) return null;
  const data = result.data;
  if (!data || data.type !== 'file' || typeof data.content !== 'string' || data.encoding !== 'base64') {
    throw new SyncError('云端文件过大或格式不受支持。');
  }

  return {
    text: decoder.decode(base64ToBytes(data.content)),
    sha: data.sha || null,
    source: 'github'
  };
}

/**
 * 提交存档。sha 为云端当前版本；若已被其他操作更新，GitHub 会返回 409。
 */
export async function commitRemoteVault({ config, token, text, sha, message, _retried = false }) {
  if (!token) {
    throw new SyncError('推送前需要填写 GitHub Token。');
  }

  const payload = {
    message: message || 'chore(diary): update diary vault',
    content: bytesToBase64(encoder.encode(text)),
    branch: config.branch
  };
  if (sha) payload.sha = sha;

  try {
    const url = new URL(contentsUrl(config));
    url.searchParams.set('ref', config.branch);
    const result = await apiJson(url.toString(), {
      method: 'PUT',
      headers: {
        ...authHeaders(token),
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(payload)
    });

    return result.data;
  } catch (error) {
    if (!_retried && error instanceof SyncError && error.status === 409) {
      // 重新读取一次最新 sha 后重试一次，降低并发提交导致失败的概率。
      const latest = await fetchRemoteVault(config, token);
      if (latest && latest.sha) {
        return commitRemoteVault({ config, token, text, sha: latest.sha, message, _retried: true });
      }
    }
    throw error;
  }
}

export function repositoryUrl(config) {
  return `https://github.com/${config.owner}/${config.repo}`;
}

export function fileUrl(config) {
  return `${repositoryUrl(config)}/blob/${encodeURIComponent(config.branch)}/${config.path.split('/').map(encodeURIComponent).join('/')}`;
}
