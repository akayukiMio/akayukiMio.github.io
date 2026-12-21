import {
  createEmptyVault,
  normalizeVault,
  unlockVault,
  decryptPrivateEntries,
  mergeEntries,
  sortEntries,
  collectTags,
  collectYears
} from './vault.mjs';
import {
  escapeHtml,
  renderMarkdown,
  getExcerpt,
  estimateReadingMinutes
} from './markdown.mjs';
import { fetchSiteVault } from './sync.mjs';
import {
  displayTitle,
  formatToday,
  formatLongDate,
  parseDateParts,
  moodMark,
  weatherMark,
  formatUpdated
} from './format.mjs';

const mount = document.getElementById('diary-app');
const STUDIO_URL = new URL('../studio/', import.meta.url).href;

const state = {
  vault: createEmptyVault(),
  publicEntries: [],
  privateEntries: [],
  entries: [],
  unlocked: false,
  key: null,
  filters: {
    query: '',
    year: 'all',
    tag: 'all',
    visibility: 'all'
  },
  detailId: null,
  shellReady: false
};

function renderLoading() {
  mount.classList.add('diary-app--reader');
  mount.innerHTML = `
    <div class="diary-shell">
      <div class="diary-loading" role="status" aria-live="polite">
        <span class="diary-loading__stamp"><i class="fas fa-book-open"></i></span>
        <p>正在翻开这本日记…</p>
      </div>
    </div>
  `;
}

function renderError(message) {
  mount.innerHTML = `
    <div class="diary-shell">
      <div class="diary-error-card">
        <span class="diary-eyebrow">DIARY</span>
        <h1>这本日记暂时打不开</h1>
        <p>${escapeHtml(message || '没有读取到日记存档。')}</p>
        <div class="diary-error-card__actions">
          <button class="diary-btn diary-btn--primary" type="button" id="reader-retry">再试一次</button>
          <a class="diary-btn diary-btn--ghost-dark" href="${escapeHtml(STUDIO_URL)}">进入书房检查</a>
        </div>
      </div>
    </div>
  `;

  const retry = document.getElementById('reader-retry');
  if (retry) retry.addEventListener('click', boot);
}

function heroMarkup() {
  return `
    <section class="diary-hero" aria-labelledby="diary-hero-title">
      <div class="diary-hero__mist"></div>
      <div class="diary-hero__content">
        <p class="diary-hero__eyebrow"><span class="diary-hero__dot"></span> SEKAI NO OWARI <span>/</span> DIARY</p>
        <h1 class="diary-hero__title" id="diary-hero-title">把今天折进纸里</h1>
        <p class="diary-hero__subtitle">一些只对夜晚说的话，和愿意被看见的日子。</p>
        <div class="diary-hero__meta">
          <span><i class="fas fa-globe"></i> 公开 <b id="reader-public-count">0</b></span>
          <span class="diary-hero__meta-private" id="reader-private-meta" hidden><i class="fas fa-lock"></i> 私密 <b id="reader-private-count">0</b></span>
          <span class="diary-hero__today">${escapeHtml(formatToday())}</span>
        </div>
        <div class="diary-hero__actions">
          <a class="diary-btn diary-btn--paper" href="${escapeHtml(STUDIO_URL)}">
            <i class="fas fa-pen-nib"></i> 进入书房
          </a>
          <button class="diary-btn diary-btn--glass" type="button" id="reader-unlock-jump" data-action="scroll-lock" hidden>
            <i class="fas fa-key"></i> 解锁私密篇章
          </button>
        </div>
      </div>
      <div class="diary-hero__seal" aria-hidden="true">
        <span>日记</span>
        <small>EST. 2026</small>
      </div>
    </section>
  `;
}

function renderShell() {
  mount.classList.add('diary-app--reader');
  mount.innerHTML = `
    <div class="diary-shell">
      ${heroMarkup()}
      <div class="diary-reader-layout">
        <section class="diary-reader-main" aria-label="日记列表">
          <div class="diary-toolbar" role="search">
            <label class="diary-search">
              <i class="fas fa-search" aria-hidden="true"></i>
              <input type="search" id="reader-search" placeholder="搜索标题、正文或标签…" autocomplete="off" aria-label="搜索日记">
            </label>
            <label class="diary-select">
              <span>年份</span>
              <select id="reader-year" aria-label="按年份筛选"><option value="all">全部年份</option></select>
            </label>
            <label class="diary-select">
              <span>标签</span>
              <select id="reader-tag" aria-label="按标签筛选"><option value="all">全部标签</option></select>
            </label>
          </div>
          <div class="diary-resultbar">
            <p class="diary-result-note" id="reader-count" aria-live="polite"></p>
            <div class="diary-segment" id="reader-visibility" role="group" aria-label="可见范围" hidden>
              <button type="button" data-visibility="all" aria-pressed="true">全部</button>
              <button type="button" data-visibility="public" aria-pressed="false">公开</button>
              <button type="button" data-visibility="private" aria-pressed="false">私密</button>
            </div>
          </div>
          <div class="diary-feed" id="reader-feed"></div>
        </section>
        <aside class="diary-reader-aside" aria-label="日记侧栏">
          <section class="diary-card diary-lock-card" id="reader-lock-panel"></section>
          <section class="diary-card diary-about-card">
            <p class="diary-eyebrow">ABOUT THIS BOOK</p>
            <h2>关于这本日记</h2>
            <p>公开的篇章像窗台上的信，谁路过都能读；私密的篇章会被 AES-GCM 加密，只在你的浏览器里、用你的口令解开。</p>
            <ul class="diary-about-list">
              <li><i class="fas fa-cloud"></i><span>存档放在静态站点里，不需要服务器。</span></li>
              <li><i class="fas fa-shield-halved"></i><span>口令不会上传，也不会被站点记录。</span></li>
              <li><i class="fas fa-moon"></i><span>关闭页面后，私密内容会自动重新上锁。</span></li>
            </ul>
            <a class="diary-text-link" href="${escapeHtml(STUDIO_URL)}">去书房写一页 <i class="fas fa-arrow-right"></i></a>
          </section>
        </aside>
      </div>
      <dialog class="diary-dialog diary-dialog--reader" id="reader-dialog" aria-labelledby="reader-dialog-title">
        <div class="diary-dialog__panel">
          <button class="diary-dialog__close" type="button" data-action="close-dialog" aria-label="关闭阅读窗口">
            <i class="fas fa-xmark"></i>
          </button>
          <div id="reader-dialog-body"></div>
        </div>
      </dialog>
    </div>
  `;

  state.shellReady = true;
  bindShell();
  updateHero();
  renderFilters();
  renderLockPanel();
  renderFeed();
}

function updateHero() {
  const publicCount = document.getElementById('reader-public-count');
  if (publicCount) publicCount.textContent = String(state.publicEntries.length);

  const privateMeta = document.getElementById('reader-private-meta');
  const privateCount = document.getElementById('reader-private-count');
  const jump = document.getElementById('reader-unlock-jump');
  const hasPrivateContent = Boolean(state.vault.verifier && state.vault.privateBox);

  if (privateMeta) {
    privateMeta.hidden = !(state.unlocked && state.privateEntries.length > 0);
    if (privateCount) privateCount.textContent = String(state.privateEntries.length);
  }

  if (jump) {
    jump.hidden = !(hasPrivateContent && !state.unlocked);
  }
}

function hasPrivateContent() {
  return Boolean(state.vault.verifier && state.vault.privateBox);
}

function renderLockPanel() {
  const panel = document.getElementById('reader-lock-panel');
  if (!panel) return;

  if (state.unlocked) {
    panel.innerHTML = `
      <p class="diary-eyebrow">PRIVATE DRAWER</p>
      <div class="diary-lock-card__icon diary-lock-card__icon--open"><i class="fas fa-lock-open"></i></div>
      <h2>私密篇章已解锁</h2>
      <p>${state.privateEntries.length > 0
        ? `已解开 ${state.privateEntries.length} 篇只属于自己的日记。它们只会留在这个标签页里。`
        : '口令已经通过验证，这本日记里暂时还没有私密篇章。'}</p>
      <button class="diary-btn diary-btn--soft diary-btn--block" type="button" data-action="lock">
        <i class="fas fa-lock"></i> 重新上锁
      </button>
    `;
    return;
  }

  if (hasPrivateContent()) {
    panel.innerHTML = `
      <p class="diary-eyebrow">PRIVATE DRAWER</p>
      <div class="diary-lock-card__icon"><i class="fas fa-lock"></i></div>
      <h2>私密篇章</h2>
      <p>有些页码只留给夜晚。输入口令，在这台设备上把它们解开。</p>
      <form class="diary-form" id="reader-unlock-form" novalidate>
        <label class="diary-visually-hidden" for="reader-passphrase">日记口令</label>
        <input class="diary-input" type="password" id="reader-passphrase" name="passphrase" placeholder="输入日记口令" autocomplete="current-password" required>
        <p class="diary-form-error" id="reader-unlock-error" role="alert"></p>
        <button class="diary-btn diary-btn--primary diary-btn--block" type="submit">
          <i class="fas fa-key"></i> 解锁
        </button>
      </form>
      <small class="diary-lock-card__hint">口令只在本机参与解密，不会被上传。</small>
    `;
    return;
  }

  panel.innerHTML = `
    <p class="diary-eyebrow">PRIVATE DRAWER</p>
    <div class="diary-lock-card__icon diary-lock-card__icon--quiet"><i class="fas fa-feather-pointed"></i></div>
    <h2>${state.vault.verifier ? '私密抽屉还是空的' : '还没有为日记上锁'}</h2>
    <p>${state.vault.verifier
      ? '口令已经设置好了。等第一篇私密日记被写下，它会出现在这里。'
      : '进入书房设置一个口令，就可以把不想公开的篇章锁起来。'}</p>
    <a class="diary-btn diary-btn--soft diary-btn--block" href="${escapeHtml(STUDIO_URL)}">
      <i class="fas fa-pen-nib"></i> 进入书房
    </a>
  `;
}

function fillSelect(select, allLabel, values, selected) {
  if (!select) return;
  select.innerHTML = `<option value="all">${allLabel}</option>${values
    .map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`)
    .join('')}`;
  select.value = values.includes(selected) ? selected : 'all';
}

function renderFilters() {
  const years = collectYears(state.entries);
  const tags = collectTags(state.entries).map((item) => item.name);

  if (!years.includes(state.filters.year)) state.filters.year = 'all';
  if (!tags.includes(state.filters.tag)) state.filters.tag = 'all';
  if (!state.unlocked) state.filters.visibility = 'all';

  fillSelect(document.getElementById('reader-year'), '全部年份', years, state.filters.year);
  fillSelect(document.getElementById('reader-tag'), '全部标签', tags, state.filters.tag);

  const segment = document.getElementById('reader-visibility');
  if (segment) {
    segment.hidden = !state.unlocked;
    segment.querySelectorAll('button[data-visibility]').forEach((button) => {
      const active = button.dataset.visibility === state.filters.visibility;
      button.classList.toggle('is-active', active);
      button.setAttribute('aria-pressed', active ? 'true' : 'false');
    });
  }
}

function getFilteredEntries() {
  const query = state.filters.query.trim().toLowerCase();
  const list = state.entries.filter((entry) => {
    if (state.filters.visibility === 'public' && entry.visibility !== 'public') return false;
    if (state.filters.visibility === 'private' && entry.visibility !== 'private') return false;
    if (state.filters.year !== 'all' && entry.date.slice(0, 4) !== state.filters.year) return false;
    if (state.filters.tag !== 'all' && !(entry.tags || []).includes(state.filters.tag)) return false;
    if (!query) return true;

    const haystack = [
      entry.title,
      entry.body,
      entry.mood,
      entry.weather,
      ...(entry.tags || [])
    ].join('\n').toLowerCase();

    return haystack.includes(query);
  });

  return sortEntries(list);
}

function badgeMarkup(entry) {
  const badges = [];
  if (entry.pinned) {
    badges.push('<span class="diary-chip diary-chip--pin"><i class="fas fa-thumbtack"></i> 置顶</span>');
  }
  if (entry.visibility === 'private') {
    badges.push('<span class="diary-chip diary-chip--private"><i class="fas fa-lock"></i> 私密</span>');
  }
  if (entry.mood) {
    badges.push(`<span class="diary-chip">${escapeHtml(moodMark(entry.mood))}</span>`);
  }
  if (entry.weather) {
    badges.push(`<span class="diary-chip">${escapeHtml(weatherMark(entry.weather))}</span>`);
  }
  return badges.join('');
}

function entryCardMarkup(entry) {
  const parts = parseDateParts(entry.date) || { day: '--', month: '--', year: '----' };
  const excerpt = getExcerpt(entry.body, 160);
  const minutes = estimateReadingMinutes(entry.body);
  const tags = (entry.tags || [])
    .map((tag) => `<span class="diary-tag">#${escapeHtml(tag)}</span>`)
    .join('');
  const title = displayTitle(entry);
  const badgeHtml = badgeMarkup(entry);

  return `
    <article class="diary-card diary-entry${entry.visibility === 'private' ? ' diary-entry--private' : ''}" data-entry-id="${escapeHtml(entry.id)}" tabindex="0" role="button" aria-label="阅读《${escapeHtml(title)}》">
      <div class="diary-entry__stamp" aria-hidden="true">
        <span class="diary-entry__day">${escapeHtml(parts.day)}</span>
        <span class="diary-entry__month">${escapeHtml(parts.year)} · ${escapeHtml(parts.month)}</span>
      </div>
      <div class="diary-entry__body">
        <div class="diary-entry__top">
          <div class="diary-entry__chips">${badgeHtml}</div>
          <span class="diary-entry__readtime">约 ${minutes} 分钟</span>
        </div>
        <h2 class="diary-entry__title">${escapeHtml(title)}</h2>
        <p class="diary-entry__excerpt">${escapeHtml(excerpt || '这一页只留下了日期，还没有写下正文。')}</p>
        <div class="diary-entry__footer">
          <div class="diary-tags">${tags}</div>
          <span class="diary-entry__more">阅读全文 <i class="fas fa-arrow-right"></i></span>
        </div>
      </div>
    </article>
  `;
}

function emptyFeedMarkup() {
  const hasAny = state.entries.length > 0;
  const filtered = getFilteredEntries();

  if (hasAny && filtered.length === 0) {
    return `
      <div class="diary-empty">
        <span class="diary-empty__icon"><i class="fas fa-feather-pointed"></i></span>
        <h2>没有找到符合条件的篇章</h2>
        <p>换一个词，或者把筛选放宽一点。</p>
        <button class="diary-btn diary-btn--soft" type="button" data-action="clear-filters">清除筛选</button>
      </div>
    `;
  }

  if (!state.unlocked && !state.publicEntries.length) {
    return `
      <div class="diary-empty">
        <span class="diary-empty__icon"><i class="fas fa-moon"></i></span>
        <h2>公开区域还空着</h2>
        <p>${hasPrivateContent()
          ? '有些页码也许上了锁。试试在右侧输入口令，把私密篇章解开。'
          : '等第一页被写下，风会把它带到这儿。'}</p>
        <a class="diary-btn diary-btn--primary" href="${escapeHtml(STUDIO_URL)}"><i class="fas fa-pen-nib"></i> 去书房写第一页</a>
      </div>
    `;
  }

  if (!state.entries.length) {
    return `
      <div class="diary-empty">
        <span class="diary-empty__icon"><i class="fas fa-feather-pointed"></i></span>
        <h2>这本日记还没有篇章</h2>
        <p>它正等着第一行字。</p>
        <a class="diary-btn diary-btn--primary" href="${escapeHtml(STUDIO_URL)}"><i class="fas fa-pen-nib"></i> 去书房写第一页</a>
      </div>
    `;
  }

  return `
    <div class="diary-empty">
      <span class="diary-empty__icon"><i class="fas fa-feather-pointed"></i></span>
      <h2>没有找到符合条件的篇章</h2>
      <p>换一个词，或者把筛选放宽一点。</p>
      <button class="diary-btn diary-btn--soft" type="button" data-action="clear-filters">清除筛选</button>
    </div>
  `;
}

function renderFeed() {
  const feed = document.getElementById('reader-feed');
  const countNode = document.getElementById('reader-count');
  if (!feed) return;

  const entries = getFilteredEntries();
  const total = state.entries.length;
  const privateCount = state.privateEntries.length;

  if (countNode) {
    if (!total) {
      countNode.textContent = '还没有篇章';
    } else if (entries.length !== total) {
      countNode.textContent = `共 ${total} 篇 · 当前显示 ${entries.length} 篇`;
    } else if (state.unlocked) {
      countNode.textContent = `共 ${total} 篇 · 已解锁 ${privateCount} 篇私密`;
    } else {
      countNode.textContent = `共 ${total} 篇公开日记`;
    }
  }

  feed.innerHTML = entries.length
    ? entries.map(entryCardMarkup).join('')
    : emptyFeedMarkup();
}

function openEntry(entryId) {
  const entry = state.entries.find((item) => item.id === entryId);
  const dialog = document.getElementById('reader-dialog');
  const body = document.getElementById('reader-dialog-body');
  if (!entry || !dialog || !body) return;

  state.detailId = entry.id;
  const parts = parseDateParts(entry.date);
  const tags = (entry.tags || [])
    .map((tag) => `<span class="diary-tag">#${escapeHtml(tag)}</span>`)
    .join('');
  const metaBits = [formatLongDate(entry.date), `约 ${estimateReadingMinutes(entry.body)} 分钟`];
  if (entry.mood) metaBits.push(`${moodMark(entry.mood)}`);
  if (entry.weather) metaBits.push(`${weatherMark(entry.weather)}`);

  body.innerHTML = `
    <header class="diary-detail__head">
      <div class="diary-detail__kicker">
        <span>${parts ? `${escapeHtml(parts.year)} / ${escapeHtml(parts.month)} / ${escapeHtml(parts.day)}` : ''}</span>
        ${entry.visibility === 'private' ? '<span class="diary-chip diary-chip--private"><i class="fas fa-lock"></i> 私密</span>' : ''}
        ${entry.pinned ? '<span class="diary-chip diary-chip--pin"><i class="fas fa-thumbtack"></i> 置顶</span>' : ''}
      </div>
      <h2 class="diary-detail__title" id="reader-dialog-title">${escapeHtml(displayTitle(entry))}</h2>
      <p class="diary-detail__meta">${metaBits.map(escapeHtml).join(' · ')}</p>
      ${tags ? `<div class="diary-tags diary-detail__tags">${tags}</div>` : ''}
    </header>
    <div class="diary-md">${renderMarkdown(entry.body || '……')}</div>
    <footer class="diary-detail__foot">
      <span><i class="fas fa-pen-nib"></i> ${entry.visibility === 'private' ? '只属于你的篇章' : '公开篇章'}</span>
      <span>最后修改 ${escapeHtml(formatUpdated(entry.updatedAt))}</span>
    </footer>
  `;

  if (!dialog.open) dialog.showModal();
  document.body.classList.add('diary-modal-open');
  const closeButton = dialog.querySelector('[data-action="close-dialog"]');
  if (closeButton) closeButton.focus();
}

function closeDialog() {
  const dialog = document.getElementById('reader-dialog');
  if (dialog && dialog.open) dialog.close();
}

function lockReader() {
  state.key = null;
  state.unlocked = false;
  state.privateEntries = [];
  state.entries = state.publicEntries;
  state.filters.visibility = 'all';
  closeDialog();
  updateHero();
  renderFilters();
  renderLockPanel();
  renderFeed();
}

async function unlockReader(form) {
  const input = form.querySelector('input[name="passphrase"]');
  const errorNode = form.querySelector('.diary-form-error');
  const button = form.querySelector('button[type="submit"]');
  const passphrase = input ? input.value : '';

  if (!passphrase) {
    if (errorNode) errorNode.textContent = '请输入口令。';
    if (input) input.focus();
    return;
  }

  if (button) {
    button.disabled = true;
    button.innerHTML = '<span class="diary-spinner"></span> 正在解密…';
  }
  if (errorNode) errorNode.textContent = '';

  try {
    const key = await unlockVault(state.vault, passphrase);
    const privateEntries = await decryptPrivateEntries(state.vault, key);
    state.key = key;
    state.privateEntries = privateEntries;
    state.entries = mergeEntries(state.publicEntries, privateEntries);
    state.unlocked = true;
    state.filters.visibility = 'all';

    updateHero();
    renderFilters();
    renderLockPanel();
    renderFeed();
  } catch (error) {
    if (errorNode) errorNode.textContent = error instanceof Error ? error.message : '解锁失败，请重试。';
    if (button) {
      button.disabled = false;
      button.innerHTML = '<i class="fas fa-key"></i> 解锁';
    }
    if (input) input.select();
  }
}

function clearFilters() {
  state.filters = { query: '', year: 'all', tag: 'all', visibility: state.unlocked ? 'all' : 'all' };
  const search = document.getElementById('reader-search');
  if (search) search.value = '';
  renderFilters();
  renderFeed();
}

function debounce(fn, delay) {
  let timer = null;
  return (...args) => {
    clearTimeout(timer);
    timer = setTimeout(() => fn(...args), delay);
  };
}

function bindShell() {
  const shell = mount.querySelector('.diary-shell');
  if (!shell) return;

  const search = document.getElementById('reader-search');
  const year = document.getElementById('reader-year');
  const tag = document.getElementById('reader-tag');
  const visibility = document.getElementById('reader-visibility');

  if (search) {
    search.addEventListener('input', debounce(() => {
      state.filters.query = search.value;
      renderFeed();
    }, 90));
  }

  if (year) {
    year.addEventListener('change', () => {
      state.filters.year = year.value;
      renderFeed();
    });
  }

  if (tag) {
    tag.addEventListener('change', () => {
      state.filters.tag = tag.value;
      renderFeed();
    });
  }

  if (visibility) {
    visibility.addEventListener('click', (event) => {
      const button = event.target.closest('button[data-visibility]');
      if (!button) return;
      state.filters.visibility = button.dataset.visibility;
      renderFilters();
      renderFeed();
    });
  }

  shell.addEventListener('submit', (event) => {
    if (event.target.id !== 'reader-unlock-form') return;
    event.preventDefault();
    unlockReader(event.target);
  });

  shell.addEventListener('click', (event) => {
    const action = event.target.closest('[data-action]');
    if (action) {
      if (action.dataset.action === 'close-dialog') {
        closeDialog();
        return;
      }
      if (action.dataset.action === 'scroll-lock') {
        const panel = document.getElementById('reader-lock-panel');
        if (panel) panel.scrollIntoView({ behavior: 'smooth', block: 'center' });
        const input = document.getElementById('reader-passphrase');
        if (input) setTimeout(() => input.focus(), 320);
        return;
      }
      if (action.dataset.action === 'lock') {
        lockReader();
        return;
      }
      if (action.dataset.action === 'clear-filters') {
        clearFilters();
        return;
      }
    }

    const entryCard = event.target.closest('.diary-entry');
    if (entryCard && entryCard.dataset.entryId) {
      openEntry(entryCard.dataset.entryId);
    }
  });

  shell.addEventListener('keydown', (event) => {
    if (event.key !== 'Enter' && event.key !== ' ') return;
    const entryCard = event.target.closest('.diary-entry');
    if (!entryCard || event.target !== entryCard) return;
    event.preventDefault();
    openEntry(entryCard.dataset.entryId);
  });

  const dialog = document.getElementById('reader-dialog');
  if (dialog) {
    dialog.addEventListener('close', () => {
      state.detailId = null;
      document.body.classList.remove('diary-modal-open');
    });
    dialog.addEventListener('click', (event) => {
      if (event.target === dialog) closeDialog();
    });
  }
}

async function boot() {
  renderLoading();

  try {
    const remote = await fetchSiteVault();
    if (!remote) {
      state.vault = createEmptyVault();
    } else {
      let raw;
      try {
        raw = JSON.parse(remote.text);
      } catch {
        throw new Error('日记存档不是有效的 JSON。');
      }
      state.vault = normalizeVault(raw);
    }
    state.publicEntries = state.vault.publicEntries;
    state.entries = state.publicEntries;
    state.privateEntries = [];
    state.unlocked = false;
    state.key = null;
    renderShell();
  } catch (error) {
    renderError(error instanceof Error ? error.message : '读取日记时发生了未知错误。');
  }
}

window.addEventListener('pagehide', () => {
  if (state.unlocked) lockReader();
});

boot();
