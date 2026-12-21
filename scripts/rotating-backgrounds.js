'use strict';

const fs = require('fs');
const path = require('path');

const IMAGE_EXTENSIONS = new Set([
  '.jpg', '.jpeg', '.png', '.webp', '.gif', '.avif', '.bmp'
]);
const ROTATING_FOLDER = '轮换背景';

/**
 * 扫描 source/img/轮换背景/（含子目录）下的所有图片，返回可用于主题配置的 URL 列表。
 * 这样以后只要把图片丢进这个文件夹，重新构建时就会自动加入轮换。
 */
function collectRotatingBackgroundImages(sourceDir) {
  const folderPath = path.join(sourceDir, 'img', ROTATING_FOLDER);
  if (!fs.existsSync(folderPath)) return [];

  const urls = [];

  function walk(currentDir) {
    const entries = fs.readdirSync(currentDir, { withFileTypes: true });

    for (const entry of entries) {
      if (entry.name.startsWith('.')) continue;

      const fullPath = path.join(currentDir, entry.name);
      if (entry.isDirectory()) {
        walk(fullPath);
        continue;
      }
      if (!entry.isFile()) continue;

      const extension = path.extname(entry.name).toLowerCase();
      if (!IMAGE_EXTENSIONS.has(extension)) continue;

      const relativePath = path.relative(folderPath, fullPath)
        .split(path.sep)
        .join('/');

      urls.push(`/img/${ROTATING_FOLDER}/${relativePath}`);
    }
  }

  walk(folderPath);
  urls.sort((left, right) => left.localeCompare(right, 'zh-CN'));
  return urls;
}

module.exports = { collectRotatingBackgroundImages };

if (typeof hexo !== 'undefined' && hexo && hexo.extend) {
  hexo.extend.filter.register('before_generate', function () {
    if (!hexo.theme || !hexo.theme.config) return;

    const sourceDir = this && this.source_dir ? this.source_dir : hexo.source_dir;
    const images = collectRotatingBackgroundImages(sourceDir);

    if (images.length > 0) {
      hexo.theme.config.background = images;
      hexo.theme.config.default_top_img = images;
      hexo.log.info(`[rotating-bg] 已载入 ${images.length} 张轮换背景（source/img/${ROTATING_FOLDER}）。`);
    } else {
      hexo.theme.config.background = '#f5f1e8';
      hexo.theme.config.default_top_img = false;
      hexo.log.warn(`[rotating-bg] source/img/${ROTATING_FOLDER} 里没有可用图片，已使用纯色背景。`);
    }
  });
}
