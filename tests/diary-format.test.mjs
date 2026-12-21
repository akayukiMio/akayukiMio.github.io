import test from 'node:test';
import assert from 'node:assert/strict';

import { moodMark, weatherMark } from '../source/diary/js/format.mjs';

test('custom mood and weather text stays exactly as entered', () => {
  assert.equal(moodMark('微醺'), '微醺');
  assert.equal(weatherMark('起雾的清晨'), '起雾的清晨');
});

test('built-in mood and weather still get their marks', () => {
  assert.equal(moodMark('平静'), '🌙 平静');
  assert.equal(weatherMark('雨'), '🌧️ 雨');
  assert.equal(moodMark(''), '');
});
