import {
  createEmptyVault,
  createEntry,
  normalizeVault,
  normalizeTags,
  initializeVault,
  unlockVault,
  decryptPrivateEntries,
  mergeEntries,
  serializeVault,
  rekeyVault,
  sortEntries,
  todayString,
  MOOD_OPTIONS,
  WEATHER_OPTIONS,
  VAULT_LOCAL_KEY,
  SYNC_CONFIG_KEY,
  TOKEN_LOCAL_KEY,
  TOKEN_SESSION_KEY
} from './vault.mjs';
import {
  escapeHtml,
  renderMarkdown,
  getExcerpt,
  countCharacters,
  estimateReadingMinutes
} from './markdown.mjs';
import {
  DEFAULT_SYNC_CONFIG,
  normalizeSyncConfig,
  parseRepoInput,
  fetchSiteVault,
  fetchRemoteVault,
  commitRemoteVault,
  SyncError
} from './sync.mjs';
import {
  displayTitle,
  formatShortDate,
  formatClock,
  formatFileDate,
  formatUpdated
} from './format.mjs';

const mount = document.getElementById('diary-app');
const READER_URL = new URL('../', import.meta.url).href;
const SYNC_BASE_SHA_KEY = 'sekai-diary-sync-base-v1';

const state = {
  vault: createEmptyVault(),
  entries: [],
  key: null,
  unlocked: false,
  currentId: null,
  mode: 'write',
  filter: 'all',
  query: '',
  syncConfig: normalizeSyncConfig(DEFAULT_SYNC_CONFIG),
  syncBusy: false,
  lastSavedAt: null
};

let editRevision = 0;
let savedRevision = 0;
let saveTimer = null;
let saveQueue = Promise.resolve(true);
let listTimer = null;
let toastTimer = null;
let confirmResolver = null;

function debounce(fn, delay) {
  let timer = null;
  return (...args) => {
    clearTimeout(timer);
    timer = setTimeout(() => fn(...args), delay);
  };
}

function notify(message, tone = 'info') {
  console[tone === 'error' ? 'warn' : 'log'](`[diary] ${message}`);
  const node = document.getElementById('diary-toast');
  if (!node) return;

  node.textContent = message;
  node.dataset.tone = tone;
  node.classList.add('is-visible');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => node.classList.remove('is-visible'), 4200);
}

function setMessage(node, text = '', tone = 'error') {
  if (!node) return;
  node.textContent = text;
  node.dataset.tone = tone;
}

function readSyncConfig() {
  try {
    const raw = localStorage.getItem(SYNC_CONFIG_KEY);
    if (!raw) return normalizeSyncConfig(DEFAULT_SYNC_CONFIG);
    return normalizeSyncConfig(JSON.parse(raw));
  } catch {
    return normalizeSyncConfig(DEFAULT_SYNC_CONFIG);
  }
}

function writeSyncConfig(config) {
  try {
    localStorage.setItem(SYNC_CONFIG_KEY, JSON.stringify(config));
  } catch {
    // 本地配置保存失败不影响本次会话中的同步。
  }
}

function loadLocalVault() {
  const raw = localStorage.getItem(VAULT_LOCAL_KEY);
  if (!raw) return null;
  return normalizeVault(JSON.parse(raw));
}

function saveLocalVault(vault) {
  localStorage.setItem(VAULT_LOCAL_KEY, JSON.stringify(vault));
}

function getStoredToken() {
  try {
    const saved = localStorage.getItem(TOKEN_LOCAL_KEY);
    if (saved) return saved;
  } catch {
    // 本地存储受限时退回下面的会话级读取。
  }

  try {
    const legacy = sessionStorage.getItem(TOKEN_SESSION_KEY);
    if (legacy) {
      try {
        localStorage.setItem(TOKEN_LOCAL_KEY, legacy);
        sessionStorage.removeItem(TOKEN_SESSION_KEY);
      } catch {
        // 迁移到本机配置失败时，本次会话仍可继续使用。
      }
      return legacy;
    }
  } catch {
    // 会话级存储也可能被禁用。
  }

  return '';
}

function setStoredToken(token) {
  let localStorageReady = false;

  try {
    if (token) localStorage.setItem(TOKEN_LOCAL_KEY, token);
    else localStorage.removeItem(TOKEN_LOCAL_KEY);
    localStorageReady = true;
  } catch {
    localStorageReady = false;
  }

  try {
    if (!localStorageReady && token) sessionStorage.setItem(TOKEN_SESSION_KEY, token);
    else sessionStorage.removeItem(TOKEN_SESSION_KEY);
  } catch {
    // 无痕模式等场景下可能禁用 Web Storage。
  }
}

function syncBaseKey(config) {
  return `${config.owner}/${config.repo}@${config.branch}:${config.path}`;
}

function getSyncBaseSha(config) {
  try {
    const map = JSON.parse(localStorage.getItem(SYNC_BASE_SHA_KEY) || '{}');
    return map[syncBaseKey(config)] || '';
  } catch {
    return '';
  }
}

function setSyncBaseSha(config, sha) {
  try {
    const map = JSON.parse(localStorage.getItem(SYNC_BASE_SHA_KEY) || '{}');
    map[syncBaseKey(config)] = sha || '';
    localStorage.setItem(SYNC_BASE_SHA_KEY, JSON.stringify(map));
  } catch {
    // 不保存同步基准也能正常使用，只是下次推送会多一次确认。
  }
}

function syncModalClass() {
  const open = Array.from(document.querySelectorAll('dialog[open]')).length > 0;
  document.body.classList.toggle('diary-modal-open', open);
}

function setButtonBusy(button, busy, busyText) {
  if (!button) return;
  if (busy) {
    button.dataset.originalHtml = button.innerHTML;
    button.disabled = true;
    button.innerHTML = `<span class="diary-spinner"></span> ${escapeHtml(busyText || '请稍候…')}`;
  } else {
    button.disabled = false;
    button.innerHTML = button.dataset.originalHtml || button.innerHTML;
  }
}

function renderLoading() {
  mount.classList.add('diary-app--studio');
  mount.innerHTML = `
    <div class="diary-shell">
      <div class="diary-loading" role="status" aria-live="polite">
        <span class="diary-loading__stamp"><i class="fas fa-pen-nib"></i></span>
        <p>正在收拾书桌…</p>
      </div>
    </div>
  `;
}

function renderBootError(message) {
  mount.innerHTML = `
    <div class="diary-shell">
      <div class="diary-error-card">
        <span class="diary-eyebrow">STUDIO</span>
        <h1>书房暂时进不去</h1>
        <p>${escapeHtml(message || '没有读取到日记存档。')}</p>
        <div class="diary-error-card__actions">
          <button class="diary-btn diary-btn--primary" type="button" id="studio-retry">再试一次</button>
          <a class="diary-btn diary-btn--ghost-dark" href="${escapeHtml(READER_URL)}">回到日记页</a>
        </div>
      </div>
    </div>
  `;
  const retry = document.getElementById('studio-retry');
  if (retry) retry.addEventListener('click', boot);
}

function gateFormMarkup(mode) {
  if (mode === 'setup') {
    return `
      <form class="diary-form" id="studio-setup-form" novalidate>
        <label class="diary-form-field">
          <span>新口令</span>
          <input type="password" id="setup-passphrase" name="passphrase" autocomplete="new-password" placeholder="至少 8 个字符" required>
        </label>
        <label class="diary-form-field">
          <span>再输入一次</span>
          <input type="password" id="setup-confirm" name="confirm" autocomplete="new-password" placeholder="确认口令" required>
        </label>
        <p class="diary-form-error" role="alert"></p>
        <button class="diary-btn diary-btn--primary diary-btn--block" type="submit">
          <i class="fas fa-lock"></i> 为书房上锁并开始
        </button>
      </form>
      <p class="diary-auth-footnote">口令只参与本机加密，不会上传，也不会保存在云端。请把它记在只有你知道的地方。</p>
    `;
  }

  return `
    <form class="diary-form" id="studio-unlock-form" novalidate>
      <label class="diary-form-field">
        <span>口令</span>
        <input type="password" id="unlock-passphrase" name="passphrase" autocomplete="current-password" placeholder="输入书房口令" required>
      </label>
      <p class="diary-form-error" role="alert"></p>
      <button class="diary-btn diary-btn--primary diary-btn--block" type="submit">
        <i class="fas fa-key"></i> 解锁书房
      </button>
    </form>
    <p class="diary-auth-footnote">关闭或刷新页面后，私密内容会自动重新上锁。若忘记口令，只能通过备份恢复。</p>
  `;
}

function gateMarkup(mode, notice) {
  const setup = mode === 'setup';
  return `
    <div class="diary-shell diary-auth-shell">
      <section class="diary-hero diary-hero--gate" aria-labelledby="studio-gate-title">
        <div class="diary-hero__content">
          <p class="diary-hero__eyebrow"><span class="diary-hero__dot"></span> THE STUDY <span>/</span> PRIVATE</p>
          <h1 class="diary-hero__title" id="studio-gate-title">书房</h1>
          <p class="diary-hero__subtitle">写下来，就有了归处。再决定，它要不要被看见。</p>
        </div>
        <div class="diary-hero__actions">
          <a class="diary-btn diary-btn--glass" href="${escapeHtml(READER_URL)}"><i class="fas fa-arrow-left"></i> 回到日记</a>
        </div>
        <div class="diary-hero__seal" aria-hidden="true"><span>書房</span><small>PRIVATE EDITION</small></div>
      </section>
      <section class="diary-card diary-auth-card">
        <div class="diary-auth-card__main">
          <p class="diary-eyebrow">${setup ? 'FIRST PAGE' : 'WELCOME BACK'}</p>
          <h2>${setup ? '给书房上锁' : '回到你的书桌'}</h2>
          <p class="diary-auth-card__lead">${setup
            ? '设置一个只属于你的口令。私密篇章的标题、日期、标签和正文都会在保存前加密。'
            : '输入口令，解开那些只属于自己的篇章。'}</p>
          ${notice ? `<p class="diary-auth-notice" role="status">${escapeHtml(notice)}</p>` : ''}
          ${gateFormMarkup(mode)}
          ${setup ? `
            <div class="diary-auth-warning">
              <i class="fas fa-circle-exclamation"></i>
              <span>忘记口令后，私密篇章无法找回。请把它记在只有你知道的地方，并定期导出备份。</span>
            </div>` : ''}
        </div>
        <aside class="diary-auth-card__side">
          <p class="diary-eyebrow">HOW IT WORKS</p>
          <ul class="diary-auth-features">
            <li><i class="fas fa-lock"></i><div><b>端到端加密</b><span>私密篇章在离开浏览器前，已经被 AES-GCM 加密。</span></div></li>
            <li><i class="fas fa-desktop"></i><div><b>本地优先</b><span>改动先保存在这台设备，再由你决定何时推送。</span></div></li>
            <li><i class="fas fa-cloud"></i><div><b>静态站点也能有隐私</b><span>线上只托管密文，不需要自建数据库。</span></div></li>
          </ul>
          <blockquote>“有些话不必被很多人读到，但它们值得被留下来的方式。”</blockquote>
        </aside>
      </section>
    </div>
  `;
}

function clearUiTransient() {
  clearTimeout(saveTimer);
  saveTimer = null;
  clearTimeout(listTimer);
  listTimer = null;
  state.syncBusy = false;
  document.body.classList.remove('diary-modal-open');
}

function releaseEditorState() {
  clearUiTransient();
  state.unlocked = false;
  state.key = null;
  state.entries = [];
  state.currentId = null;
  state.query = '';
  state.filter = 'all';
  state.mode = 'write';
}

function renderGate(mode, notice = '') {
  releaseEditorState();
  mount.classList.add('diary-app--studio');
  mount.innerHTML = gateMarkup(mode, notice);

  const form = document.getElementById(mode === 'setup' ? 'studio-setup-form' : 'studio-unlock-form');
  if (form) {
    form.addEventListener('submit', mode === 'setup' ? handleSetupSubmit : handleUnlockSubmit);
    const input = form.querySelector('input');
    if (input) input.focus();
  }
}

async function handleSetupSubmit(event) {
  event.preventDefault();
  const form = event.currentTarget;
  const passphrase = form.elements.passphrase.value;
  const confirmation = form.elements.confirm.value;
  const errorNode = form.querySelector('.diary-form-error');
  const button = form.querySelector('button[type="submit"]');

  if (passphrase.length < 8) {
    setMessage(errorNode, '口令至少需要 8 个字符。');
    form.elements.passphrase.focus();
    return;
  }
  if (passphrase !== confirmation) {
    setMessage(errorNode, '两次输入的口令不一致。');
    form.elements.confirm.focus();
    return;
  }

  setMessage(errorNode, '');
  setButtonBusy(button, true, '正在上锁…');

  try {
    const result = await initializeVault(state.vault, passphrase);
    result.vault.updatedAt = new Date().toISOString();
    state.vault = result.vault;
    state.key = result.key;
    state.entries = sortEntries(state.vault.publicEntries);
    state.unlocked = true;
    state.lastSavedAt = new Date();

    let storageWarning = '';
    try {
      saveLocalVault(state.vault);
    } catch {
      storageWarning = '浏览器本地存储不可用，改动只会保留在内存里，请尽快推送。';
    }

    renderWorkspace();
    if (storageWarning) notify(storageWarning, 'error');
  } catch (error) {
    setMessage(errorNode, error instanceof Error ? error.message : '设置口令失败，请重试。');
    setButtonBusy(button, false);
    form.elements.passphrase.select();
  }
}

async function handleUnlockSubmit(event) {
  event.preventDefault();
  const form = event.currentTarget;
  const passphrase = form.elements.passphrase.value;
  const errorNode = form.querySelector('.diary-form-error');
  const button = form.querySelector('button[type="submit"]');

  if (!passphrase) {
    setMessage(errorNode, '请输入口令。');
    form.elements.passphrase.focus();
    return;
  }

  setMessage(errorNode, '');
  setButtonBusy(button, true, '正在解锁…');

  try {
    const key = await unlockVault(state.vault, passphrase);
    const privateEntries = await decryptPrivateEntries(state.vault, key);
    state.key = key;
    state.entries = sortEntries(mergeEntries(state.vault.publicEntries, privateEntries));
    state.unlocked = true;
    state.lastSavedAt = new Date();
    renderWorkspace();
  } catch (error) {
    setMessage(errorNode, error instanceof Error ? error.message : '解锁失败，请重试。');
    setButtonBusy(button, false);
    form.elements.passphrase.select();
  }
}

function datalistOptionsMarkup(options) {
  return options
    .map((option) => `<option value="${escapeHtml(option)}"></option>`)
    .join('');
}

function workspaceMarkup() {
  return `
    <div class="diary-shell diary-studio-shell">
      <section class="diary-hero diary-hero--studio" aria-labelledby="studio-hero-title">
        <div class="diary-hero__content">
          <p class="diary-hero__eyebrow"><span class="diary-hero__dot"></span> THE STUDY <span>/</span> PRIVATE</p>
          <h1 class="diary-hero__title" id="studio-hero-title">书房</h1>
          <p class="diary-hero__subtitle">写下来，就有了归处。再决定，它要不要被看见。</p>
          <div class="diary-hero__meta">
            <span class="diary-save-status" id="studio-save-status" data-status="saved" aria-live="polite"><i class="fas fa-circle-check"></i> 已保存</span>
            <span><i class="fas fa-lock"></i> 私密篇章已加密</span>
          </div>
        </div>
        <div class="diary-hero__actions diary-hero__actions--studio">
          <button class="diary-btn diary-btn--paper" type="button" data-action="open-sync"><i class="fas fa-cloud-arrow-up"></i> 同步到站点</button>
          <button class="diary-btn diary-btn--glass" type="button" data-action="open-settings"><i class="fas fa-gear"></i> 设置</button>
          <button class="diary-btn diary-btn--glass" type="button" data-action="lock"><i class="fas fa-lock"></i> 锁定</button>
        </div>
        <div class="diary-hero__seal" aria-hidden="true"><span>書房</span><small>PRIVATE EDITION</small></div>
      </section>

      <div class="diary-studio-grid">
        <aside class="diary-card diary-ledger" aria-label="日记列表">
          <div class="diary-ledger__head">
            <div><p class="diary-eyebrow">LEDGER</p><h2>篇章</h2></div>
            <span class="diary-ledger__total" id="studio-entry-count"></span>
          </div>
          <button class="diary-btn diary-btn--primary diary-btn--block" type="button" data-action="new-entry">
            <i class="fas fa-plus"></i> 写一篇新日记
          </button>
          <label class="diary-search diary-search--compact">
            <i class="fas fa-search" aria-hidden="true"></i>
            <input type="search" id="studio-search" placeholder="搜索篇章…" autocomplete="off" aria-label="搜索篇章">
          </label>
          <div class="diary-ledger__filters" id="studio-filters" role="group" aria-label="筛选篇章">
            <button type="button" data-filter="all" class="is-active">全部 <b data-count="all">0</b></button>
            <button type="button" data-filter="public">公开 <b data-count="public">0</b></button>
            <button type="button" data-filter="private">私密 <b data-count="private">0</b></button>
          </div>
          <div class="diary-ledger__list" id="studio-entry-list"></div>
        </aside>

        <section class="diary-card diary-sheet" aria-label="日记编辑区">
          <div class="diary-empty diary-empty--sheet" id="studio-empty" hidden>
            <span class="diary-empty__icon"><i class="fas fa-feather-pointed"></i></span>
            <h2>这一页还没有字</h2>
            <p>从右边选一篇，或者写一篇新的。</p>
            <button class="diary-btn diary-btn--primary" type="button" data-action="new-entry"><i class="fas fa-plus"></i> 写一篇新日记</button>
          </div>
          <div class="diary-editor" id="studio-editor" hidden>
            <div class="diary-editor__head">
              <p class="diary-eyebrow">CURRENT PAGE</p>
              <input class="diary-title-input" type="text" id="studio-title" maxlength="120" placeholder="给今天起个名字" aria-label="日记标题" autocomplete="off">
            </div>

            <div class="diary-meta-grid">
              <label class="diary-meta-field">
                <span>日期</span>
                <input type="date" id="studio-date">
              </label>
              <label class="diary-meta-field">
                <span>心情</span>
                <input type="text" id="studio-mood" list="studio-mood-options" maxlength="20" placeholder="选择或输入" autocomplete="off">
              </label>
              <label class="diary-meta-field">
                <span>天气</span>
                <input type="text" id="studio-weather" list="studio-weather-options" maxlength="20" placeholder="选择或输入" autocomplete="off">
              </label>
              <label class="diary-meta-field diary-meta-field--tags">
                <span>标签</span>
                <input type="text" id="studio-tags" placeholder="用逗号隔开，如：夜晚，散步" autocomplete="off">
              </label>
            </div>
            <datalist id="studio-mood-options">${datalistOptionsMarkup(MOOD_OPTIONS)}</datalist>
            <datalist id="studio-weather-options">${datalistOptionsMarkup(WEATHER_OPTIONS)}</datalist>

            <div class="diary-editor__privacy">
              <div class="diary-visibility" role="radiogroup" aria-label="谁可以看到这篇日记">
                <label class="diary-radio">
                  <input type="radio" name="studio-visibility" value="public">
                  <span><i class="fas fa-globe"></i> 公开</span>
                </label>
                <label class="diary-radio">
                  <input type="radio" name="studio-visibility" value="private">
                  <span><i class="fas fa-lock"></i> 私密</span>
                </label>
              </div>
              <label class="diary-check">
                <input type="checkbox" id="studio-pinned">
                <span><i class="fas fa-thumbtack"></i> 置顶</span>
              </label>
              <p class="diary-privacy-hint" id="studio-privacy-hint" aria-live="polite"></p>
            </div>

            <div class="diary-editor-bar">
              <div class="diary-mode-tabs" role="group" aria-label="编辑模式">
                <button type="button" data-editor-mode="write" class="is-active"><i class="fas fa-pen"></i> 书写</button>
                <button type="button" data-editor-mode="preview"><i class="fas fa-eye"></i> 预览</button>
              </div>
              <div class="diary-format-tools" id="studio-format-tools" aria-label="Markdown 工具">
                <button type="button" data-format="bold" title="加粗" aria-label="加粗"><i class="fas fa-bold"></i></button>
                <button type="button" data-format="italic" title="斜体" aria-label="斜体"><i class="fas fa-italic"></i></button>
                <button type="button" data-format="heading" title="标题" aria-label="插入标题"><i class="fas fa-heading"></i></button>
                <button type="button" data-format="quote" title="引用" aria-label="插入引用"><i class="fas fa-quote-left"></i></button>
                <button type="button" data-format="list" title="列表" aria-label="插入列表"><i class="fas fa-list-ul"></i></button>
                <button type="button" data-format="code" title="代码块" aria-label="插入代码块"><i class="fas fa-code"></i></button>
                <button type="button" data-format="link" title="链接" aria-label="插入链接"><i class="fas fa-link"></i></button>
                <button type="button" data-format="image" title="图片" aria-label="插入图片"><i class="fas fa-image"></i></button>
                <button type="button" data-format="hr" title="分割线" aria-label="插入分割线"><i class="fas fa-minus"></i></button>
              </div>
            </div>

            <div class="diary-editor-body">
              <textarea id="studio-body" class="diary-body-input" spellcheck="false" placeholder="写点什么吧。这里只有你能看到未公开的部分。&#10;&#10;支持简单的 Markdown：标题、列表、引用、加粗、链接与图片。"></textarea>
              <div class="diary-md diary-preview" id="studio-preview" hidden></div>
            </div>

            <div class="diary-sheet__footer">
              <div class="diary-sheet__stats">
                <span id="studio-stats"></span>
                <span id="studio-updated"></span>
              </div>
              <button class="diary-btn diary-btn--danger-quiet" type="button" data-action="delete-entry">
                <i class="fas fa-trash-can"></i> 删除这一页
              </button>
            </div>
          </div>
        </section>
      </div>

      <dialog class="diary-dialog diary-dialog--settings" id="studio-settings" aria-labelledby="studio-settings-title">
        <div class="diary-dialog__panel diary-settings">
          <button class="diary-dialog__close" type="button" data-close-settings aria-label="关闭设置"><i class="fas fa-xmark"></i></button>
          <header class="diary-settings__head">
            <p class="diary-eyebrow">SETTINGS</p>
            <h2 id="studio-settings-title">书房设置</h2>
            <p>所有改动会先自动保存在本机浏览器。只有点击推送时，存档才会提交到 GitHub。</p>
          </header>

          <div class="diary-settings__tabs" role="tablist" aria-label="设置分类">
            <button type="button" role="tab" id="settings-tab-sync" data-settings-tab="sync" class="is-active" aria-selected="true" aria-controls="settings-panel-sync">云端同步</button>
            <button type="button" role="tab" id="settings-tab-security" data-settings-tab="security" aria-selected="false" aria-controls="settings-panel-security">安全与备份</button>
          </div>

          <section class="diary-settings__panel" id="settings-panel-sync" data-settings-panel="sync" role="tabpanel" aria-labelledby="settings-tab-sync">
            <div class="diary-settings__lead">
              <span class="diary-settings__icon"><i class="fas fa-cloud-arrow-up"></i></span>
              <div>
                <h3>同步到 GitHub Pages</h3>
                <p>推送后 GitHub Actions 会自动重新构建，公开日记随之更新；私密内容始终以密文提交。</p>
              </div>
            </div>
            <form class="diary-form" id="sync-form" novalidate>
              <label class="diary-form-field">
                <span>仓库</span>
                <input type="text" id="sync-repo" placeholder="owner/repo 或仓库地址" autocomplete="off" spellcheck="false">
              </label>
              <div class="diary-form-row">
                <label class="diary-form-field">
                  <span>分支</span>
                  <input type="text" id="sync-branch" autocomplete="off" spellcheck="false">
                </label>
                <label class="diary-form-field">
                  <span>存档路径</span>
                  <input type="text" id="sync-path" autocomplete="off" spellcheck="false">
                </label>
              </div>
              <label class="diary-form-field">
                <span>GitHub Token</span>
                <input type="password" id="sync-token" placeholder="fine-grained token" autocomplete="off" spellcheck="false">
              </label>
              <p class="diary-form-hint">
                建议创建一个仅限本仓库的 Fine-grained token，并只授予 <b>Contents: Read and write</b>。
                <a href="https://github.com/settings/personal-access-tokens/new" target="_blank" rel="noopener noreferrer">去创建 <i class="fas fa-arrow-up-right-from-square"></i></a>
              </p>
              <p class="diary-form-hint">Token 保存在这台设备的浏览器本地配置里，之后打开书房会自动填入；不写进仓库或线上存档。公共设备上使用后请清除。</p>
              <div class="diary-token-actions">
                <button class="diary-btn diary-btn--danger-quiet" type="button" data-action="clear-token"><i class="fas fa-eraser"></i> 清除本机 Token</button>
              </div>
              <p class="diary-sync-message" id="sync-message" data-tone="info" role="status" aria-live="polite"></p>
              <div class="diary-settings__actions">
                <button class="diary-btn diary-btn--ghost-dark" type="button" data-sync-action="pull"><i class="fas fa-cloud-arrow-down"></i> 拉取云端</button>
                <button class="diary-btn diary-btn--primary" type="button" data-sync-action="push"><i class="fas fa-cloud-arrow-up"></i> 推送到站点</button>
              </div>
            </form>
          </section>

          <section class="diary-settings__panel" id="settings-panel-security" data-settings-panel="security" role="tabpanel" aria-labelledby="settings-tab-security" hidden>
            <div class="diary-settings__block">
              <h3>更换口令</h3>
              <p>更换后会立刻用新口令重新加密所有私密篇章。记得再推送一次到站点。</p>
              <form class="diary-form" id="studio-rekey-form" novalidate>
                <div class="diary-form-row">
                  <label class="diary-form-field">
                    <span>新口令</span>
                    <input type="password" id="rekey-passphrase" autocomplete="new-password" placeholder="至少 8 个字符">
                  </label>
                  <label class="diary-form-field">
                    <span>再输入一次</span>
                    <input type="password" id="rekey-confirm" autocomplete="new-password" placeholder="再次输入">
                  </label>
                </div>
                <p class="diary-form-error" id="rekey-message" role="alert"></p>
                <button class="diary-btn diary-btn--primary" type="submit"><i class="fas fa-key"></i> 更新口令</button>
              </form>
            </div>

            <div class="diary-settings__block">
              <h3>备份与恢复</h3>
              <p>导出的备份仍保持加密状态，可以放进网盘或 U 盘。导入备份会替换当前书房中的全部日记。</p>
              <div class="diary-settings__backup-row">
                <button class="diary-btn diary-btn--ghost-dark" type="button" data-action="export-backup"><i class="fas fa-download"></i> 导出备份</button>
              </div>
              <form class="diary-form diary-form--import" id="studio-import-form" novalidate>
                <label class="diary-form-field">
                  <span>选择备份文件</span>
                  <input type="file" id="import-file" accept="application/json,.json">
                </label>
                <label class="diary-form-field">
                  <span>备份口令（若备份设有口令）</span>
                  <input type="password" id="import-passphrase" autocomplete="off" placeholder="没有则留空">
                </label>
                <p class="diary-form-error" id="import-message" role="alert"></p>
                <button class="diary-btn diary-btn--ghost-dark" type="submit"><i class="fas fa-upload"></i> 导入备份</button>
              </form>
            </div>

            <div class="diary-settings__privacy-note">
              <i class="fas fa-shield-halved"></i>
              <p>口令只保存在当前页面的内存里；本地缓存与备份中只有密文。刷新、关闭页面或点击「锁定」后需要重新输入口令。</p>
            </div>
          </section>
        </div>
      </dialog>

      <dialog class="diary-dialog diary-dialog--confirm" id="studio-confirm" aria-labelledby="studio-confirm-title">
        <div class="diary-dialog__panel">
          <p class="diary-eyebrow">PLEASE CONFIRM</p>
          <h2 id="studio-confirm-title">确认操作</h2>
          <p class="diary-confirm__message" id="studio-confirm-message"></p>
          <div class="diary-confirm__actions">
            <button class="diary-btn diary-btn--ghost-dark" type="button" data-confirm="cancel">取消</button>
            <button class="diary-btn diary-btn--primary" type="button" data-confirm="ok" id="studio-confirm-ok">确认</button>
          </div>
        </div>
      </dialog>

      <div class="diary-toast" id="diary-toast" role="status" aria-live="polite"></div>
    </div>
  `;
}

function renderWorkspace() {
  clearUiTransient();
  state.unlocked = true;
  editRevision = 0;
  savedRevision = 0;
  state.lastSavedAt = new Date();

  mount.classList.add('diary-app--studio');
  mount.innerHTML = workspaceMarkup();
  bindWorkspace();

  const first = sortEntries(state.entries)[0] || null;
  state.currentId = first ? first.id : null;
  if (first) selectEntry(first.id);
  else clearEditor();
  setSaveStatus('saved');
}

function setSaveStatus(status) {
  const node = document.getElementById('studio-save-status');
  if (!node) return;
  node.dataset.status = status;

  if (status === 'saving') {
    node.innerHTML = '<span class="diary-spinner"></span> 正在保存…';
  } else if (status === 'dirty') {
    node.innerHTML = '<i class="fas fa-pen"></i> 改动待保存';
  } else if (status === 'error') {
    node.innerHTML = '<i class="fas fa-triangle-exclamation"></i> 保存失败';
  } else {
    const time = state.lastSavedAt ? ` · ${formatClock(state.lastSavedAt)}` : '';
    node.innerHTML = `<i class="fas fa-circle-check"></i> 本机已保存${escapeHtml(time)}`;
  }
}

function markDirty() {
  editRevision += 1;
  setSaveStatus('dirty');
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    saveTimer = null;
    queueSave();
  }, 550);
}

function queueSave() {
  clearTimeout(saveTimer);
  saveTimer = null;
  if (!state.unlocked) return Promise.resolve(false);

  const revision = editRevision;
  setSaveStatus('saving');

  saveQueue = saveQueue.then(async () => {
    if (!state.unlocked) return false;
    const vault = await serializeVault(state.vault, state.entries, state.key);
    if (!state.unlocked) return false;
    state.vault = vault;
    saveLocalVault(vault);
    savedRevision = revision;
    state.lastSavedAt = new Date();
    if (revision === editRevision) setSaveStatus('saved');
    else setSaveStatus('dirty');
    return true;
  }).catch((error) => {
    console.error('[diary] 本地保存失败', error);
    setSaveStatus('error');
    notify(`本地保存失败：${error instanceof Error ? error.message : '未知错误'}`, 'error');
    return false;
  });

  return saveQueue.then((ok) => ok);
}

async function flushSave() {
  clearTimeout(saveTimer);
  saveTimer = null;
  if (!state.unlocked) return false;
  if (editRevision === savedRevision) return true;
  return queueSave();
}

function confirmAction({ title, message, confirmText = '确认', danger = false }) {
  const dialog = document.getElementById('studio-confirm');
  if (!dialog) return Promise.resolve(window.confirm(message));

  return new Promise((resolve) => {
    confirmResolver = resolve;
    document.getElementById('studio-confirm-title').textContent = title;
    document.getElementById('studio-confirm-message').textContent = message;
    const okButton = document.getElementById('studio-confirm-ok');
    okButton.textContent = confirmText;
    okButton.classList.toggle('diary-btn--danger', danger);
    okButton.classList.toggle('diary-btn--primary', !danger);
    if (dialog.open) dialog.close();
    dialog.showModal();
    okButton.focus();
    syncModalClass();
  });
}

function settleConfirm(value) {
  const dialog = document.getElementById('studio-confirm');
  const resolver = confirmResolver;
  confirmResolver = null;
  if (dialog && dialog.open) dialog.close();
  if (resolver) resolver(value);
  syncModalClass();
}

function openSettings(tab = 'sync') {
  const dialog = document.getElementById('studio-settings');
  if (!dialog) return;
  fillSyncForm();
  setSettingsTab(tab);
  setSyncMessage('');
  setMessage(document.getElementById('rekey-message'), '');
  setMessage(document.getElementById('import-message'), '');
  if (!dialog.open) {
    dialog.showModal();
    syncModalClass();
  }
}

function closeSettings(force = false) {
  const dialog = document.getElementById('studio-settings');
  if (!dialog || !dialog.open) return;
  if (state.syncBusy && !force) return;
  const tokenInput = document.getElementById('sync-token');
  setStoredToken(tokenInput ? tokenInput.value.trim() : '');
  dialog.close();
  syncModalClass();
}

function setSettingsTab(tab) {
  const dialog = document.getElementById('studio-settings');
  if (!dialog) return;
  dialog.querySelectorAll('[data-settings-tab]').forEach((button) => {
    const active = button.dataset.settingsTab === tab;
    button.classList.toggle('is-active', active);
    button.setAttribute('aria-selected', active ? 'true' : 'false');
  });
  dialog.querySelectorAll('[data-settings-panel]').forEach((panel) => {
    panel.hidden = panel.dataset.settingsPanel !== tab;
  });
}

function fillSyncForm() {
  const config = state.syncConfig;
  const repo = document.getElementById('sync-repo');
  const branch = document.getElementById('sync-branch');
  const path = document.getElementById('sync-path');
  const token = document.getElementById('sync-token');
  if (repo) repo.value = `${config.owner}/${config.repo}`;
  if (branch) branch.value = config.branch;
  if (path) path.value = config.path;
  if (token) token.value = getStoredToken();
}

function setSyncMessage(text, tone = 'info') {
  const node = document.getElementById('sync-message');
  if (!node) return;
  node.textContent = text;
  node.dataset.tone = tone;
}

function setSyncBusy(busy, message = '') {
  state.syncBusy = busy;
  const dialog = document.getElementById('studio-settings');
  if (!dialog) return;
  dialog.classList.toggle('is-busy', busy);
  const closeButton = dialog.querySelector('[data-close-settings]');
  if (closeButton) closeButton.disabled = busy;
  dialog.querySelectorAll('[data-sync-action]').forEach((button) => {
    button.disabled = busy;
  });
  if (message) setSyncMessage(message, 'info');
}

function readSyncContext() {
  const repoValue = document.getElementById('sync-repo').value.trim();
  const pair = parseRepoInput(repoValue);
  if (!pair) {
    throw new Error('仓库请填写 owner/repo，或粘贴完整的 GitHub 仓库地址。');
  }
  const [owner, repo] = pair.split('/');
  const config = normalizeSyncConfig({
    owner,
    repo,
    branch: document.getElementById('sync-branch').value.trim(),
    path: document.getElementById('sync-path').value.trim()
  });
  const token = document.getElementById('sync-token').value.trim();

  state.syncConfig = config;
  writeSyncConfig(config);
  setStoredToken(token);

  return { config, token };
}

async function handlePull() {
  if (state.syncBusy) return;

  let context;
  try {
    context = readSyncContext();
  } catch (error) {
    setSyncMessage(error instanceof Error ? error.message : '同步设置格式不正确。', 'error');
    return;
  }

  setSyncBusy(true, '正在读取云端存档…');

  try {
    if (!(await flushSave())) {
      throw new Error('本地保存失败，暂时不能拉取，避免覆盖尚未落盘的改动。');
    }

    const remote = await fetchRemoteVault(context.config, context.token);
    if (!remote) {
      throw new Error('云端还没有日记存档。请先推送一次来创建它。');
    }

    let nextVault;
    try {
      nextVault = normalizeVault(JSON.parse(remote.text));
    } catch {
      throw new Error('云端存档无法解析，已停止拉取。');
    }

    const same = JSON.stringify(nextVault) === JSON.stringify(state.vault);
    if (same) {
      if (remote.sha) setSyncBaseSha(context.config, remote.sha);
      setSyncBusy(false);
      setSyncMessage('云端版本与本地一致，无需拉取。', 'success');
      return;
    }

    const ok = await confirmAction({
      title: '用云端版本覆盖本地？',
      message: '本地尚未推送的改动会被替换。拉取后需要重新输入口令解锁。',
      confirmText: '覆盖本地',
      danger: true
    });
    if (!ok) {
      setSyncBusy(false);
      setSyncMessage('已取消拉取。', 'info');
      return;
    }

    try {
      saveLocalVault(nextVault);
    } catch {
      throw new Error('浏览器本地存储不可用，未能写入拉取到的存档。');
    }

    state.vault = nextVault;
    setSyncBaseSha(context.config, remote.sha || '');
    setSyncBusy(false);
    closeSettings(true);
    renderGate(nextVault.verifier ? 'unlock' : 'setup', nextVault.verifier
      ? '已从云端拉取新版存档。请重新输入口令解锁。'
      : '已从云端拉取新版存档。设置一个口令之后就可以继续书写。');
  } catch (error) {
    setSyncBusy(false);
    setSyncMessage(error instanceof Error ? error.message : '拉取失败。', 'error');
  }
}

async function handlePush() {
  if (state.syncBusy) return;

  let context;
  try {
    context = readSyncContext();
  } catch (error) {
    setSyncMessage(error instanceof Error ? error.message : '同步设置格式不正确。', 'error');
    return;
  }

  if (!context.token) {
    setSyncMessage('这个浏览器里还没有保存 Token。请粘贴一次；之后上传会自动使用。', 'error');
    const tokenInput = document.getElementById('sync-token');
    if (tokenInput) tokenInput.focus();
    return;
  }

  setSyncBusy(true, '正在保存本地改动…');

  try {
    if (!(await flushSave())) {
      throw new Error('本地保存失败，已停止推送，避免把旧版本提交到云端。');
    }

    setSyncBusy(true, '正在读取云端版本…');
    const remote = await fetchRemoteVault(context.config, context.token);
    let sha = remote ? remote.sha : null;
    let remoteVault = null;
    if (remote) {
      try {
        remoteVault = normalizeVault(JSON.parse(remote.text));
      } catch {
        remoteVault = null;
      }
    }

    let needsConfirm = false;
    if (remote) {
      const same = remoteVault && JSON.stringify(remoteVault) === JSON.stringify(state.vault);
      const baseSha = getSyncBaseSha(context.config);
      needsConfirm = !same && (!baseSha || remote.sha !== baseSha);
    }

    if (needsConfirm) {
      const ok = await confirmAction({
        title: '用本地版本覆盖云端？',
        message: '云端有一份不同的存档。继续会用当前书房的内容覆盖它。',
        confirmText: '覆盖云端',
        danger: true
      });
      if (!ok) {
        setSyncBusy(false);
        setSyncMessage('已取消推送。', 'info');
        return;
      }
    }

    setSyncBusy(true, '正在提交到 GitHub…');
    const text = `${JSON.stringify(state.vault, null, 2)}\n`;
    const result = await commitRemoteVault({
      config: context.config,
      token: context.token,
      text,
      sha,
      message: `diary: 更新日记存档（${state.entries.length} 篇）`
    });

    const nextSha = result && result.content ? result.content.sha : '';
    setSyncBaseSha(context.config, nextSha || '');
    setSyncBusy(false);
    setSyncMessage('已推送到站点。GitHub Actions 构建完成后，日记页会自动更新。', 'success');
    notify('已推送到站点，正在等待 GitHub Actions 构建。', 'success');
  } catch (error) {
    setSyncBusy(false);
    const message = error instanceof SyncError || error instanceof Error
      ? error.message
      : '推送失败。';
    setSyncMessage(message, 'error');
    notify('推送失败，请查看设置里的提示。', 'error');
  }
}

async function handleRekey(event) {
  event.preventDefault();
  const form = event.currentTarget;
  const passphrase = document.getElementById('rekey-passphrase').value;
  const confirmation = document.getElementById('rekey-confirm').value;
  const messageNode = document.getElementById('rekey-message');
  const button = form.querySelector('button[type="submit"]');

  if (passphrase.length < 8) {
    setMessage(messageNode, '新口令至少需要 8 个字符。');
    return;
  }
  if (passphrase !== confirmation) {
    setMessage(messageNode, '两次输入的新口令不一致。');
    return;
  }

  setMessage(messageNode, '');
  setButtonBusy(button, true, '正在重新加密…');

  try {
    const result = await rekeyVault(state.vault, state.entries, passphrase);
    state.vault = result.vault;
    state.key = result.key;
    savedRevision = editRevision;
    state.lastSavedAt = new Date();
    try {
      saveLocalVault(result.vault);
    } catch {
      throw new Error('口令已更换，但浏览器本地存储不可用，请尽快推送保存。');
    }
    setSaveStatus('saved');
    form.reset();
    setMessage(messageNode, '口令已更新。请记得推送一次，让线上版本也使用新口令。', 'success');
    notify('口令已更新。', 'success');
  } catch (error) {
    setMessage(messageNode, error instanceof Error ? error.message : '更新口令失败。');
  } finally {
    setButtonBusy(button, false);
  }
}

async function handleExportBackup() {
  const messageNode = document.getElementById('import-message');
  try {
    if (!(await flushSave())) {
      throw new Error('本地保存失败，暂时无法导出完整备份。');
    }
    const text = `${JSON.stringify(state.vault, null, 2)}\n`;
    const blob = new Blob([text], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `diary-backup-${formatFileDate()}.json`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    setMessage(messageNode, '备份已开始下载。请妥善保管这份文件。', 'success');
    notify('加密备份已导出。', 'success');
  } catch (error) {
    setMessage(messageNode, error instanceof Error ? error.message : '导出备份失败。');
  }
}

async function handleImport(event) {
  event.preventDefault();
  const fileInput = document.getElementById('import-file');
  const passphraseInput = document.getElementById('import-passphrase');
  const messageNode = document.getElementById('import-message');
  const file = fileInput && fileInput.files ? fileInput.files[0] : null;

  if (!file) {
    setMessage(messageNode, '请选择一份备份文件。');
    return;
  }

  setMessage(messageNode, '正在读取备份…');

  try {
    let backup;
    try {
      backup = normalizeVault(JSON.parse(await file.text()));
    } catch {
      throw new Error('这份文件不是有效的日记备份。');
    }

    let importedEntries;
    let importedVault;
    let importedKey = state.key;

    if (backup.verifier) {
      const backupPassphrase = passphraseInput.value;
      if (!backupPassphrase) {
        throw new Error('这份备份设有口令，请填写备份口令。');
      }
      try {
        const backupKey = await unlockVault(backup, backupPassphrase);
        const privateEntries = await decryptPrivateEntries(backup, backupKey);
        importedEntries = mergeEntries(backup.publicEntries, privateEntries);
        importedVault = backup;
        importedKey = backupKey;
      } catch (error) {
        throw new Error(error instanceof Error ? error.message : '备份口令不正确。');
      }
    } else {
      importedEntries = backup.publicEntries;
      importedVault = await serializeVault(state.vault, importedEntries, state.key);
    }

    const ok = await confirmAction({
      title: '导入这份备份？',
      message: '导入会替换书房当前的本地全部篇章。云端版本不会被自动修改。',
      confirmText: '导入并替换',
      danger: true
    });
    if (!ok) {
      setMessage(messageNode, '已取消导入。', 'info');
      return;
    }

    try {
      saveLocalVault(importedVault);
    } catch {
      throw new Error('浏览器本地存储不可用，未能写入导入的存档。');
    }

    state.vault = importedVault;
    state.key = importedKey;
    state.entries = sortEntries(importedEntries);
    closeSettings(true);
    renderWorkspace();
    notify('备份已导入。', 'success');
  } catch (error) {
    setMessage(messageNode, error instanceof Error ? error.message : '导入备份失败。');
  }
}

function setEditorMode(mode) {
  state.mode = mode;
  const editor = document.getElementById('studio-editor');
  const body = document.getElementById('studio-body');
  const preview = document.getElementById('studio-preview');
  const tools = document.getElementById('studio-format-tools');
  if (!editor || !body || !preview) return;

  editor.querySelectorAll('[data-editor-mode]').forEach((button) => {
    button.classList.toggle('is-active', button.dataset.editorMode === mode);
  });
  body.hidden = mode !== 'write';
  preview.hidden = mode !== 'preview';
  if (tools) tools.hidden = mode !== 'write';

  if (mode === 'preview') {
    const entry = getCurrentEntry();
    const markdown = entry ? entry.body : '';
    preview.innerHTML = markdown.trim()
      ? renderMarkdown(markdown)
      : '<p class="diary-preview-empty">这一页还没有正文。回到「书写」写下第一行吧。</p>';
  }
}

function updateStats() {
  const entry = getCurrentEntry();
  const stats = document.getElementById('studio-stats');
  const updated = document.getElementById('studio-updated');
  if (!entry) return;
  if (stats) {
    stats.textContent = `${countCharacters(entry.body)} 字 · 约 ${estimateReadingMinutes(entry.body)} 分钟`;
  }
  if (updated) {
    updated.textContent = `最后修改 ${formatUpdated(entry.updatedAt)}`;
  }
}

function updatePrivacyHint() {
  const hint = document.getElementById('studio-privacy-hint');
  const entry = getCurrentEntry();
  if (!hint || !entry) return;
  const isPrivate = entry.visibility === 'private';
  hint.dataset.visibility = entry.visibility;
  hint.innerHTML = isPrivate
    ? '<i class="fas fa-lock"></i> 私密：标题、日期、标签和正文都会加密，只有输入口令才能解开。'
    : '<i class="fas fa-globe"></i> 公开：推送后，任何打开日记页的人都能读到这一篇。';
}

function getCurrentEntry() {
  return state.entries.find((entry) => entry.id === state.currentId) || null;
}

function populateEditor(entry) {
  const editor = document.getElementById('studio-editor');
  const empty = document.getElementById('studio-empty');
  if (!editor || !empty) return;

  editor.hidden = false;
  empty.hidden = true;
  editor.classList.toggle('is-private', entry.visibility === 'private');

  document.getElementById('studio-title').value = entry.title;
  document.getElementById('studio-date').value = entry.date;
  document.getElementById('studio-tags').value = entry.tags.join('，');
  document.getElementById('studio-body').value = entry.body;
  document.getElementById('studio-pinned').checked = entry.pinned;
  document.getElementById('studio-mood').value = entry.mood;
  document.getElementById('studio-weather').value = entry.weather;

  const radio = editor.querySelector(`input[name="studio-visibility"][value="${entry.visibility}"]`);
  if (radio) radio.checked = true;

  setEditorMode('write');
  updateStats();
  updatePrivacyHint();
}

function clearEditor() {
  state.currentId = null;
  const editor = document.getElementById('studio-editor');
  const empty = document.getElementById('studio-empty');
  if (editor) editor.hidden = true;
  if (empty) empty.hidden = false;
  const preview = document.getElementById('studio-preview');
  if (preview) preview.innerHTML = '';
}

function selectEntry(id, { focusTitle = false } = {}) {
  const entry = state.entries.find((item) => item.id === id);
  if (!entry) {
    clearEditor();
    return;
  }
  state.currentId = id;
  populateEditor(entry);
  renderList();
  if (focusTitle) {
    const title = document.getElementById('studio-title');
    if (title) {
      title.focus();
      title.select();
    }
  }
}

function entryMatchesQuery(entry, query) {
  if (!query) return true;
  const haystack = [
    entry.title,
    entry.body,
    entry.mood,
    entry.weather,
    ...(entry.tags || [])
  ].join('\n').toLowerCase();
  return haystack.includes(query);
}

function ledgerEntries() {
  const query = state.query.trim().toLowerCase();
  return sortEntries(state.entries.filter((entry) => {
    if (state.filter === 'public' && entry.visibility !== 'public') return false;
    if (state.filter === 'private' && entry.visibility !== 'private') return false;
    return entryMatchesQuery(entry, query);
  }));
}

function ledgerItemMarkup(entry) {
  const active = entry.id === state.currentId;
  const visibilityIcon = entry.visibility === 'private'
    ? '<i class="fas fa-lock" aria-label="私密"></i>'
    : '<i class="fas fa-globe" aria-label="公开"></i>';
  return `
    <button class="diary-ledger-item${active ? ' is-active' : ''}" type="button" data-entry-id="${escapeHtml(entry.id)}" aria-current="${active ? 'true' : 'false'}">
      <span class="diary-ledger-item__top">
        <span class="diary-ledger-item__date">${escapeHtml(formatShortDate(entry.date))}</span>
        <span class="diary-ledger-item__marks">
          ${entry.pinned ? '<i class="fas fa-thumbtack" aria-label="置顶"></i>' : ''}
          ${visibilityIcon}
        </span>
      </span>
      <span class="diary-ledger-item__title">${escapeHtml(displayTitle(entry))}</span>
      <span class="diary-ledger-item__excerpt">${escapeHtml(getExcerpt(entry.body, 64) || '空白页')}</span>
    </button>
  `;
}

function renderList() {
  const list = document.getElementById('studio-entry-list');
  if (!list) return;

  const counts = {
    all: state.entries.length,
    public: state.entries.filter((entry) => entry.visibility === 'public').length,
    private: state.entries.filter((entry) => entry.visibility === 'private').length
  };

  const total = document.getElementById('studio-entry-count');
  if (total) total.textContent = `${counts.all} 篇`;

  document.querySelectorAll('#studio-filters [data-count]').forEach((node) => {
    node.textContent = String(counts[node.dataset.count] || 0);
  });
  document.querySelectorAll('#studio-filters [data-filter]').forEach((button) => {
    button.classList.toggle('is-active', button.dataset.filter === state.filter);
  });

  const entries = ledgerEntries();
  if (!entries.length) {
    list.innerHTML = `
      <div class="diary-ledger__empty">
        <i class="fas fa-feather-pointed"></i>
        <p>${state.entries.length ? '没有找到匹配的篇章。' : '还没有篇章。写下第一页吧。'}</p>
      </div>
    `;
    return;
  }

  list.innerHTML = entries.map(ledgerItemMarkup).join('');
}

function scheduleListRender() {
  clearTimeout(listTimer);
  listTimer = setTimeout(() => {
    listTimer = null;
    renderList();
  }, 200);
}

function getEditorFields() {
  return {
    title: document.getElementById('studio-title'),
    date: document.getElementById('studio-date'),
    mood: document.getElementById('studio-mood'),
    weather: document.getElementById('studio-weather'),
    tags: document.getElementById('studio-tags'),
    pinned: document.getElementById('studio-pinned'),
    body: document.getElementById('studio-body'),
    visibility: document.querySelector('input[name="studio-visibility"]:checked')
  };
}

function onEditorFieldChange() {
  const entry = getCurrentEntry();
  if (!entry) return;
  const fields = getEditorFields();
  const previousVisibility = entry.visibility;

  entry.title = fields.title.value.slice(0, 120).trim();
  entry.date = fields.date.value || todayString();
  entry.mood = fields.mood.value.trim();
  entry.weather = fields.weather.value.trim();
  entry.tags = normalizeTags(fields.tags.value);
  entry.pinned = fields.pinned.checked;
  entry.body = fields.body.value;
  entry.visibility = fields.visibility && fields.visibility.value === 'public' ? 'public' : 'private';
  entry.updatedAt = new Date().toISOString();

  if (previousVisibility !== entry.visibility && state.filter !== 'all') {
    state.filter = 'all';
    renderList();
  } else {
    scheduleListRender();
  }

  updateStats();
  updatePrivacyHint();
  markDirty();
}

function applyFormat(kind) {
  const body = document.getElementById('studio-body');
  if (!body) return;

  const start = body.selectionStart;
  const end = body.selectionEnd;
  const selected = body.value.slice(start, end);

  const wrap = (before, after, placeholder) => {
    const content = selected || placeholder;
    body.setRangeText(`${before}${content}${after}`, start, end, 'end');
    const contentStart = start + before.length;
    body.setSelectionRange(contentStart, contentStart + content.length);
  };

  const prefixLine = (prefix) => {
    const lineStart = body.value.lastIndexOf('\n', start - 1) + 1;
    body.setRangeText(prefix, lineStart, lineStart, 'end');
    body.setSelectionRange(body.selectionStart + prefix.length, body.selectionEnd + prefix.length);
  };

  switch (kind) {
    case 'bold':
      wrap('**', '**', '粗体文字');
      break;
    case 'italic':
      wrap('*', '*', '斜体文字');
      break;
    case 'heading':
      prefixLine('## ');
      break;
    case 'quote':
      prefixLine('> ');
      break;
    case 'list':
      prefixLine('- ');
      break;
    case 'code':
      wrap('```\n', '\n```', '代码');
      break;
    case 'link':
      wrap('[', '](https://)', '链接文字');
      break;
    case 'image':
      wrap('![', '](https://)', '图片描述');
      break;
    case 'hr':
      body.setRangeText('\n\n---\n\n', start, end, 'end');
      break;
    default:
      return;
  }

  body.focus();
  body.dispatchEvent(new Event('input', { bubbles: true }));
}

function createNewEntry() {
  const blank = state.entries.find((entry) => !entry.title.trim() && !entry.body.trim());
  if (blank) {
    state.filter = 'all';
    state.query = '';
    const search = document.getElementById('studio-search');
    if (search) search.value = '';
    selectEntry(blank.id, { focusTitle: true });
    notify('这里还有一页空白，先写点什么吧。');
    return;
  }

  const entry = createEntry();
  state.entries = sortEntries([...state.entries, entry]);
  state.filter = 'all';
  state.query = '';
  const search = document.getElementById('studio-search');
  if (search) search.value = '';
  selectEntry(entry.id, { focusTitle: true });
  markDirty();
}

async function handleDelete() {
  const entry = getCurrentEntry();
  if (!entry) return;

  const ok = await confirmAction({
    title: `删除《${displayTitle(entry)}》？`,
    message: '这一页会从本地存档中移除。推送之后，线上版本也会删除它。',
    confirmText: '删除这一页',
    danger: true
  });
  if (!ok) return;

  const sorted = sortEntries(state.entries);
  const index = sorted.findIndex((item) => item.id === entry.id);
  const next = sorted[index + 1] || sorted[index - 1] || null;

  state.entries = state.entries.filter((item) => item.id !== entry.id);
  if (next) selectEntry(next.id);
  else clearEditor();

  markDirty();
  renderList();
  notify(`已删除《${displayTitle(entry)}》。`, 'info');
}

function handleEditorClick(event) {
  const modeButton = event.target.closest('[data-editor-mode]');
  if (modeButton) {
    setEditorMode(modeButton.dataset.editorMode);
    return true;
  }
  const formatButton = event.target.closest('[data-format]');
  if (formatButton) {
    applyFormat(formatButton.dataset.format);
    return true;
  }
  return false;
}

function isSyncAction(target) {
  return target.closest('[data-sync-action]');
}

function bindWorkspace() {
  const shell = mount.querySelector('.diary-shell');
  if (!shell) return;

  const title = document.getElementById('studio-title');
  const date = document.getElementById('studio-date');
  const mood = document.getElementById('studio-mood');
  const weather = document.getElementById('studio-weather');
  const tags = document.getElementById('studio-tags');
  const pinned = document.getElementById('studio-pinned');
  const body = document.getElementById('studio-body');
  const search = document.getElementById('studio-search');
  const editor = document.getElementById('studio-editor');

  if (title) title.addEventListener('input', onEditorFieldChange);
  if (date) date.addEventListener('change', onEditorFieldChange);
  if (mood) mood.addEventListener('input', onEditorFieldChange);
  if (weather) weather.addEventListener('input', onEditorFieldChange);
  if (tags) {
    tags.addEventListener('input', onEditorFieldChange);
    tags.addEventListener('blur', () => {
      const entry = getCurrentEntry();
      if (entry) tags.value = entry.tags.join('，');
    });
  }
  if (pinned) pinned.addEventListener('change', onEditorFieldChange);
  if (body) {
    body.addEventListener('input', onEditorFieldChange);
    body.addEventListener('keydown', (event) => {
      if (event.key === 'Tab' && !event.shiftKey) {
        event.preventDefault();
        const start = body.selectionStart;
        const end = body.selectionEnd;
        body.setRangeText('  ', start, end, 'end');
        body.dispatchEvent(new Event('input', { bubbles: true }));
        return;
      }
      if ((event.ctrlKey || event.metaKey) && !event.altKey) {
        const key = event.key.toLowerCase();
        if (key === 'b') {
          event.preventDefault();
          applyFormat('bold');
        } else if (key === 'i') {
          event.preventDefault();
          applyFormat('italic');
        }
      }
    });
  }

  if (editor) {
    editor.querySelectorAll('input[name="studio-visibility"]').forEach((radio) => {
      radio.addEventListener('change', onEditorFieldChange);
    });
  }

  if (search) {
    search.addEventListener('input', debounce(() => {
      state.query = search.value;
      renderList();
    }, 90));
  }

  const sidebar = shell.querySelector('.diary-ledger');
  if (sidebar) {
    sidebar.addEventListener('click', (event) => {
      const filter = event.target.closest('[data-filter]');
      if (filter) {
        state.filter = filter.dataset.filter;
        renderList();
        return;
      }
      const item = event.target.closest('.diary-ledger-item');
      if (item) selectEntry(item.dataset.entryId);
    });
  }

  const settingsDialog = document.getElementById('studio-settings');
  const confirmDialog = document.getElementById('studio-confirm');
  const toast = document.getElementById('diary-toast');

  if (settingsDialog) {
    const tokenField = document.getElementById('sync-token');
    if (tokenField) {
      tokenField.addEventListener('input', () => setStoredToken(tokenField.value.trim()));
    }
    settingsDialog.addEventListener('click', (event) => {
      if (event.target === settingsDialog && !state.syncBusy) closeSettings();
    });
    settingsDialog.addEventListener('cancel', (event) => {
      if (state.syncBusy) event.preventDefault();
    });
    settingsDialog.addEventListener('close', () => {
      const tokenInput = document.getElementById('sync-token');
      if (tokenInput) setStoredToken(tokenInput.value.trim());
      syncModalClass();
    });
  }

  if (confirmDialog) {
    confirmDialog.addEventListener('click', (event) => {
      const action = event.target.closest('[data-confirm]');
      if (action) {
        settleConfirm(action.dataset.confirm === 'ok');
      } else if (event.target === confirmDialog) {
        settleConfirm(false);
      }
    });
    confirmDialog.addEventListener('close', () => {
      if (confirmResolver) {
        const resolver = confirmResolver;
        confirmResolver = null;
        resolver(false);
      }
      syncModalClass();
    });
  }

  shell.addEventListener('submit', (event) => {
    if (event.target.id === 'sync-form') {
      event.preventDefault();
      handlePush();
    } else if (event.target.id === 'studio-rekey-form') {
      handleRekey(event);
    } else if (event.target.id === 'studio-import-form') {
      handleImport(event);
    }
  });

  shell.addEventListener('click', (event) => {
    if (handleEditorClick(event)) return;

    const tab = event.target.closest('[data-settings-tab]');
    if (tab) {
      setSettingsTab(tab.dataset.settingsTab);
      return;
    }

    const syncButton = isSyncAction(event.target);
    if (syncButton) {
      if (syncButton.dataset.syncAction === 'pull') handlePull();
      else if (syncButton.dataset.syncAction === 'push') handlePush();
      return;
    }

    const closeButton = event.target.closest('[data-close-settings]');
    if (closeButton) {
      closeSettings();
      return;
    }

    const action = event.target.closest('[data-action]');
    if (!action) return;

    switch (action.dataset.action) {
      case 'new-entry':
        createNewEntry();
        break;
      case 'delete-entry':
        handleDelete();
        break;
      case 'lock':
        handleLockRequest();
        break;
      case 'open-settings':
        openSettings('security');
        break;
      case 'open-sync':
        openSettings('sync');
        break;
      case 'export-backup':
        handleExportBackup();
        break;
      case 'clear-token': {
        setStoredToken('');
        const tokenInput = document.getElementById('sync-token');
        if (tokenInput) tokenInput.value = '';
        setSyncMessage('已清除本机保存的 Token。', 'success');
        break;
      }
      default:
        break;
    }
  });
}

async function handleLockRequest() {
  const saved = await flushSave();
  if (!saved) {
    const ok = await confirmAction({
      title: '还有改动没有保存成功',
      message: '现在锁定会丢失这些改动。仍然要锁定吗？',
      confirmText: '仍然锁定',
      danger: true
    });
    if (!ok) return;
  }
  lockStudio();
}

function lockStudio() {
  if (state.unlocked) {
    releaseEditorState();
    renderGate(state.vault.verifier ? 'unlock' : 'setup');
  }
}

async function boot() {
  renderLoading();
  state.syncConfig = readSyncConfig();
  state.lastSavedAt = null;

  let localVault = null;
  let localError = null;
  let notice = '';

  try {
    localVault = loadLocalVault();
  } catch (error) {
    localError = error;
  }

  if (!localVault) {
    try {
      const remote = await fetchSiteVault();
      if (remote) {
        try {
          localVault = normalizeVault(JSON.parse(remote.text));
        } catch {
          throw new Error('站点上的日记存档无法解析。');
        }
        try {
          saveLocalVault(localVault);
        } catch {
          // 本地缓存写入失败时仍可继续，但会在编辑时给出提示。
        }
        if (localError) {
          notice = '浏览器里的本地缓存无法读取，已改用站点上的存档。';
        }
      } else if (localError) {
        renderBootError(`浏览器里的本地存档无法读取：${localError instanceof Error ? localError.message : '未知错误'}`);
        return;
      }
    } catch (error) {
      if (localError) {
        renderBootError(`本地缓存无法读取，且站点存档也不可用：${error instanceof Error ? error.message : '未知错误'}`);
        return;
      }
      renderBootError(error instanceof Error ? error.message : '无法读取站点上的日记存档。');
      return;
    }
  }

  if (!localVault) localVault = createEmptyVault();
  state.vault = localVault;
  renderGate(state.vault.verifier ? 'unlock' : 'setup', notice);
}

window.addEventListener('keydown', (event) => {
  if (!state.unlocked) return;
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
    event.preventDefault();
    event.stopPropagation();
    flushSave().then((ok) => {
      if (ok) notify('已保存到本地。');
      else notify('保存失败，请稍后重试。', 'error');
    });
  }
});

window.addEventListener('beforeunload', (event) => {
  if (!state.unlocked) return;
  if (editRevision !== savedRevision) {
    event.preventDefault();
    event.returnValue = '';
  }
});

document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden' && state.unlocked) {
    flushSave();
  }
});

window.addEventListener('pagehide', () => {
  if (!state.unlocked) return;
  releaseEditorState();
  renderGate(state.vault.verifier ? 'unlock' : 'setup');
});

boot();
