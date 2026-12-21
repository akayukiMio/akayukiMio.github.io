const WEEKDAYS = ['日', '一', '二', '三', '四', '五', '六'];

const MOOD_MARKS = {
  平静: '🌙',
  雀跃: '✨',
  开心: '☀️',
  想念: '🫧',
  疲惫: '🫠',
  低落: '🌧️',
  生气: '🔥',
  混沌: '🌀'
};

const WEATHER_MARKS = {
  晴: '☀️',
  阴: '☁️',
  雨: '🌧️',
  雪: '❄️',
  风: '🍃',
  雾: '🌫️',
  夜: '🌙',
  室内: '🪟'
};

export function parseDateParts(dateString) {
  const match = String(dateString || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;

  const date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  if (Number.isNaN(date.getTime())) return null;

  return {
    year: match[1],
    month: match[2],
    day: match[3],
    weekday: WEEKDAYS[date.getDay()]
  };
}

export function displayTitle(entry) {
  const title = String(entry && entry.title ? entry.title : '').trim();
  return title || '无题';
}

export function formatToday(date = new Date()) {
  const value = date instanceof Date ? date : new Date(date);
  const year = value.getFullYear();
  const month = String(value.getMonth() + 1).padStart(2, '0');
  const day = String(value.getDate()).padStart(2, '0');
  return `${year} 年 ${month} 月 ${day} 日 · 星期${WEEKDAYS[value.getDay()]}`;
}

export function formatLongDate(dateString) {
  const parts = parseDateParts(dateString);
  if (!parts) return String(dateString || '');
  return `${parts.year} 年 ${parts.month} 月 ${parts.day} 日 · 星期${parts.weekday}`;
}

export function formatShortDate(dateString) {
  const parts = parseDateParts(dateString);
  if (!parts) return String(dateString || '');
  return `${parts.year}.${parts.month}.${parts.day}`;
}

export function formatUpdated(isoString) {
  const date = new Date(isoString);
  if (Number.isNaN(date.getTime())) return '';
  return `${date.getFullYear()}.${String(date.getMonth() + 1).padStart(2, '0')}.${String(date.getDate()).padStart(2, '0')} ${String(date.getHours()).padStart(2, '0')}:${String(date.getMinutes()).padStart(2, '0')}`;
}

export function formatClock(date = new Date()) {
  const value = date instanceof Date ? date : new Date(date);
  return `${String(value.getHours()).padStart(2, '0')}:${String(value.getMinutes()).padStart(2, '0')}`;
}

export function moodMark(mood) {
  if (!mood) return '';
  const mark = MOOD_MARKS[mood];
  return mark ? `${mark} ${mood}` : mood;
}

export function weatherMark(weather) {
  if (!weather) return '';
  const mark = WEATHER_MARKS[weather];
  return mark ? `${mark} ${weather}` : weather;
}

export function formatFileDate(date = new Date()) {
  const value = date instanceof Date ? date : new Date(date);
  return `${value.getFullYear()}${String(value.getMonth() + 1).padStart(2, '0')}${String(value.getDate()).padStart(2, '0')}`;
}
