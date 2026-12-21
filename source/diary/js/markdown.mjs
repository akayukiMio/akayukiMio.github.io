/*
 * 一个很小、但没有外部依赖的 Markdown 渲染器。
 * 日记内容始终先整体转义，再把少量 Markdown 语法转换回 HTML，
 * 因此正文里的原始 HTML / 脚本不会被执行。
 */

const HTML_ESCAPES = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '"': '&quot;',
  "'": '&#39;'
};

export function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (char) => HTML_ESCAPES[char]);
}

function safeUrl(raw, { image = false } = {}) {
  const url = String(raw ?? '').trim();
  if (!url) return null;

  // 此时值来自已经转义过的文本，因此协议里不会出现原始引号。
  if (/^https?:\/\//i.test(url)) return url;
  if (!image && /^mailto:/i.test(url)) return url;
  if (/^(\/(?!\/)|#|\.{1,2}\/)/.test(url)) return url;
  return null;
}

function stash(list, html) {
  list.push(html);
  return `\u0000${list.length - 1}\u0000`;
}

export function renderInline(text) {
  let value = escapeHtml(text);
  const tokens = [];

  value = value.replace(/`([^`\n]+)`/g, (_, code) => stash(tokens, `<code>${code}</code>`));

  value = value.replace(/!\[([^\]]*)\]\(([^)\s]+)\)/g, (_, alt, url) => {
    const safe = safeUrl(url, { image: true });
    return safe ? stash(tokens, `<img class="diary-md-image" src="${safe}" alt="${alt}" loading="lazy">`) : alt;
  });

  value = value.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, (_, label, url) => {
    const safe = safeUrl(url);
    if (!safe) return label;
    const external = /^https?:\/\//i.test(safe);
    return stash(tokens, `<a href="${safe}"${external ? ' target="_blank" rel="noopener noreferrer"' : ''}>${label}</a>`);
  });

  value = value.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
  value = value.replace(/__([^_]+)__/g, '<strong>$1</strong>');
  value = value.replace(/~~([^~]+)~~/g, '<del>$1</del>');
  value = value.replace(/(^|[^*])\*([^*\n]+)\*/g, '$1<em>$2</em>');

  value = value.replace(/\n/g, '<br>');
  return value.replace(/\u0000(\d+)\u0000/g, (_, index) => tokens[Number(index)] ?? '');
}

function isBlank(line) {
  return /^\s*$/.test(line);
}

function isFence(line) {
  return /^\s{0,3}```/.test(line);
}

function isListItem(line) {
  return /^\s{0,3}[-*+]\s+/.test(line) || /^\s{0,3}\d+\.\s+/.test(line);
}

/**
 * 支持：# 标题、段落、列表、引用、分割线、围栏代码块、
 * 行内代码、粗体、斜体、删除线、链接与图片。
 */
export function renderMarkdown(source) {
  const lines = String(source ?? '').replace(/\r\n?/g, '\n').split('\n');
  const html = [];
  let paragraph = [];
  let listType = null;
  let listItems = [];

  const flushParagraph = () => {
    if (!paragraph.length) return;
    html.push(`<p>${renderInline(paragraph.join('\n'))}</p>`);
    paragraph = [];
  };

  const flushList = () => {
    if (!listType || !listItems.length) {
      listType = null;
      listItems = [];
      return;
    }
    html.push(`<${listType}>${listItems.map((item) => `<li>${renderInline(item)}</li>`).join('')}</${listType}>`);
    listType = null;
    listItems = [];
  };

  const flushAll = () => {
    flushParagraph();
    flushList();
  };

  let index = 0;
  while (index < lines.length) {
    const line = lines[index];
    const next = lines[index + 1];

    if (isBlank(line)) {
      flushAll();
      index += 1;
      continue;
    }

    if (/^\s{0,3}([-*_])(?:\s*\1){2,}\s*$/.test(line)) {
      flushAll();
      html.push('<hr>');
      index += 1;
      continue;
    }

    if (isFence(line)) {
      flushAll();
      const info = line.replace(/^\s{0,3}```/, '').trim().split(/\s+/)[0] || '';
      const language = /^[a-zA-Z0-9_+-]+$/.test(info) ? info.toLowerCase() : '';
      const code = [];
      index += 1;
      while (index < lines.length && !isFence(lines[index])) {
        code.push(lines[index]);
        index += 1;
      }
      if (index < lines.length) index += 1;
      html.push(`<pre><code${language ? ` class="language-${language}"` : ''}>${escapeHtml(code.join('\n'))}</code></pre>`);
      continue;
    }

    const heading = line.match(/^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$/);
    if (heading) {
      flushAll();
      const level = heading[1].length;
      html.push(`<h${level}>${renderInline(heading[2])}</h${level}>`);
      index += 1;
      continue;
    }

    if (/^\s{0,3}>\s?/.test(line)) {
      flushAll();
      const quoteLines = [];
      while (index < lines.length && /^\s{0,3}>\s?/.test(lines[index])) {
        quoteLines.push(lines[index].replace(/^\s{0,3}>\s?/, ''));
        index += 1;
      }
      html.push(`<blockquote><p>${renderInline(quoteLines.join('\n'))}</p></blockquote>`);
      continue;
    }

    const unordered = line.match(/^\s{0,3}[-*+]\s+(.*)$/);
    const ordered = line.match(/^\s{0,3}\d+\.\s+(.*)$/);
    if (unordered || ordered) {
      flushParagraph();
      const wantedType = unordered ? 'ul' : 'ol';
      if (listType && listType !== wantedType) flushList();
      listType = wantedType;
      listItems.push((unordered ? unordered[1] : ordered[1]).trim());
      index += 1;
      continue;
    }

    if (isListItem(next)) {
      // 当前行是普通段落，而下一行开始列表；交给下一轮处理。
      flushList();
    }

    paragraph.push(line.trim());
    index += 1;
  }

  flushAll();
  return html.join('\n');
}

export function plainText(source) {
  return String(source ?? '')
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .filter((line) => !isFence(line))
    .map((line) => line
      .replace(/^\s{0,3}>\s?/, '')
      .replace(/^\s{0,3}#{1,6}\s+/, '')
      .replace(/^\s{0,3}[-*+]\s+/, '')
      .replace(/^\s{0,3}\d+\.\s+/, '')
      .replace(/!\[([^\]]*)\]\([^)]*\)/g, '$1')
      .replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
      .replace(/[*_~`]/g, ''))
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function getExcerpt(source, maxLength = 150) {
  const text = plainText(source);
  if (text.length <= maxLength) return text;
  return `${text.slice(0, maxLength).trimEnd()}…`;
}

export function countCharacters(source) {
  return plainText(source).replace(/\s+/g, '').length;
}

export function estimateReadingMinutes(source) {
  return Math.max(1, Math.ceil(countCharacters(source) / 400));
}
