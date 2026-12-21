import test from 'node:test';
import assert from 'node:assert/strict';

import {
  escapeHtml,
  renderInline,
  renderMarkdown,
  plainText,
  getExcerpt,
  countCharacters,
  estimateReadingMinutes
} from '../source/diary/js/markdown.mjs';

test('raw HTML and script tags are escaped', () => {
  const html = renderMarkdown('<script>alert("x")</script>');
  assert.equal(html.includes('<script>'), false);
  assert.equal(html.includes('&lt;script&gt;'), true);
});

test('unsafe link protocols are not turned into anchors', () => {
  const html = renderInline('[click](javascript:alert)');
  assert.equal(html.includes('href='), false);
  assert.equal(html.includes('javascript:'), false);
  assert.equal(html.includes('<a'), false);
  assert.equal(html.includes('click'), true);
});

test('safe links get anchors and external links open safely', () => {
  const html = renderInline('[站内](/diary/)');
  assert.equal(html.includes('href="/diary/"'), true);
  assert.equal(html.includes('target="_blank"'), false);

  const external = renderInline('[站外](https://example.com/a?b=1&c=2)');
  assert.equal(external.includes('href="https://example.com/a?b=1&amp;c=2"'), true);
  assert.equal(external.includes('rel="noopener noreferrer"'), true);
});

test('basic block markdown renders', () => {
  const html = renderMarkdown([
    '# 标题',
    '',
    '第一段',
    '',
    '- 一',
    '- 二',
    '',
    '> 引用',
    '',
    '```js',
    'const a = 1 < 2;',
    '```'
  ].join('\n'));

  assert.match(html, /<h1>标题<\/h1>/);
  assert.match(html, /<p>第一段<\/p>/);
  assert.match(html, /<ul><li>一<\/li><li>二<\/li><\/ul>/);
  assert.match(html, /<blockquote><p>引用<\/p><\/blockquote>/);
  assert.match(html, /<pre><code class="language-js">const a = 1 &lt; 2;<\/code><\/pre>/);
});

test('inline formatting and code are rendered', () => {
  const html = renderInline('**粗体**、*斜体*、~~删除~~与 `code`');
  assert.equal(html.includes('<strong>粗体</strong>'), true);
  assert.equal(html.includes('<em>斜体</em>'), true);
  assert.equal(html.includes('<del>删除</del>'), true);
  assert.equal(html.includes('<code>code</code>'), true);
});

test('images only accept safe URLs', () => {
  const safe = renderInline('![图](https://example.com/a.png)');
  assert.equal(safe.includes('<img'), true);
  assert.equal(safe.includes('loading="lazy"'), true);

  const unsafe = renderInline('![图](javascript:alert)');
  assert.equal(unsafe.includes('<img'), false);
});

test('plain text helpers strip markdown syntax', () => {
  const markdown = '# 标题\n\n**粗体**与[链接](https://example.com)\n\n```\ncode\n```';
  const text = plainText(markdown);
  assert.equal(text.includes('#'), false);
  assert.equal(text.includes('**'), false);
  assert.equal(text.includes('https://example.com'), false);
  assert.equal(text.includes('链接'), true);
  assert.equal(countCharacters('你好 世界'), 4);
  assert.equal(estimateReadingMinutes('字'.repeat(401)), 2);
  assert.ok(getExcerpt('字'.repeat(30), 10).endsWith('…'));
});

test('escapeHtml handles quotes', () => {
  assert.equal(escapeHtml(`<a href="x">'&</a>`), '&lt;a href=&quot;x&quot;&gt;&#39;&amp;&lt;/a&gt;');
});
