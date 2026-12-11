import { API_URL } from './config.js';

const SESSION_KEY = 'cartridgeSession';
let memorySession = null;

export function getSession() {
  if (memorySession) return memorySession;
  try {
    const stored = localStorage.getItem(SESSION_KEY);
    if (stored) {
      const session = JSON.parse(stored);
      if (session && session.token && session.name) {
        memorySession = session;
        return session;
      }
    }
  } catch (_) {
    // Local storage may be unavailable in private or restricted browser modes.
  }
  try {
    const stored = sessionStorage.getItem(SESSION_KEY);
    if (stored) {
      const session = JSON.parse(stored);
      if (session && session.token && session.name) {
        memorySession = session;
        return session;
      }
    }
  } catch (_) {
    // Keep the in-memory session for the current page if storage is unavailable.
  }
  return null;
}

export function saveSession(session, remember = true) {
  if (!session || !session.token || !session.name) throw new Error('Сервер не повернув дані сесії.');
  memorySession = { token: session.token, name: session.name };
  try {
    localStorage.removeItem(SESSION_KEY);
  } catch (_) {
    // Continue with session storage if local storage is unavailable.
  }
  try { sessionStorage.removeItem(SESSION_KEY); } catch (_) { /* Storage may be disabled. */ }
  try {
    if (remember) localStorage.setItem(SESSION_KEY, JSON.stringify(memorySession));
    else sessionStorage.setItem(SESSION_KEY, JSON.stringify(memorySession));
  } catch (_) { /* The session stays available in memory while this page is open. */ }
  return memorySession;
}

export function clearSession() {
  memorySession = null;
  try { localStorage.removeItem(SESSION_KEY); } catch (_) { /* Storage may be disabled. */ }
  try { sessionStorage.removeItem(SESSION_KEY); } catch (_) { /* Storage may be disabled. */ }
}

export function displayActionName(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  if (/^(?:скасування|скасовано)/iu.test(raw)) return 'Скасування';
  if (/зміна коментаря/iu.test(raw)) return 'Зміна коментаря';
  if (/масова видача/iu.test(raw)) return 'Масова видача';
  if (/ручна правка/iu.test(raw)) return 'Ручна правка';
  if (/довідник/iu.test(raw)) return 'Довідник';
  if (/користувач/iu.test(raw)) return 'Користувач';
  const codeOnly = raw.match(/^(?:(?:scan|скан)\s+)?(?:етап\s*)?([абвг])$/iu);
  if (codeOnly) return ({ а: 'Прийом', б: 'Відправка на заправку', в: 'Прийом із заправки', г: 'Видача' })[codeOnly[1].toLocaleLowerCase('uk-UA')];
  const normalized = raw.toLocaleLowerCase('uk-UA').replace(/^scan\s+/i, '').replace(/^скан\s+/i, '').replace(/^етап\s*[абвг]\s*[—–:-]?\s*/iu, '').replace(/^[абвг]\s*[—–:-]\s*/iu, '');
  if (/відправк|відправлен|^б$/iu.test(normalized)) return 'Відправка на заправку';
  if (/прийом\s+із\s+заправк|повернен|^в$/iu.test(normalized)) return 'Прийом із заправки';
  if (/видач|^г$/iu.test(normalized)) return 'Видача';
  if (/прийом\s+від\s+відділен|^а$/iu.test(normalized)) return 'Прийом';
  return normalized === raw.toLocaleLowerCase('uk-UA') ? raw : normalized;
}
function isSessionError(message) {
  return /(сесі|токен|увійдіть знову|користувача вимкнено)/i.test(String(message || ''));
}

function redirectToLogin() {
  if (!window.location.pathname.endsWith('/login.html') && !window.location.pathname.endsWith('login.html')) {
    window.location.replace('login.html');
  }
}

// ТИМЧАСОВО (діагностика швидкодії): ?debug=1 на scan.html або cards.html вмикає debug для всіх викликів сторінки.
const DEBUG_PAGES = ['scan.html', 'cards.html'];
const PAGE_DEBUG = (() => {
  try {
    const page = window.location.pathname.split('/').pop();
    return DEBUG_PAGES.includes(page) && new URLSearchParams(window.location.search).get('debug') === '1';
  } catch (_) { return false; }
})();
if (PAGE_DEBUG) console.info('[API] debug увімкнено через ?debug=1: кожна відповідь міститиме _perf.');

function msOrNa(value) {
  return Number.isFinite(value) && value >= 0 ? Math.round(value) : 'н/д';
}

// Деталі запиту з Resource Timing. Для script.google.com браузер зазвичай обнуляє redirect*/responseStart,
// бо Google не надсилає Timing-Allow-Origin: тоді чесно показуємо «приховано браузером».
function resourceTimingFor(fetchStartedAt) {
  try {
    const entries = performance.getEntriesByType('resource')
      .filter(entry => entry.name === API_URL && entry.startTime >= fetchStartedAt - 5);
    const entry = entries[entries.length - 1] || null;
    if (performance.getEntriesByType('resource').length > 200) performance.clearResourceTimings();
    return entry;
  } catch (_) { return null; }
}

function printPerf(action, result, timing) {
  const perf = result && result._perf;
  const clock = result && result._perfClock;
  const serverRow = Array.isArray(perf) ? perf.find(entry => /^усього на сервері/.test(entry.step)) : null;
  const serverMs = serverRow ? Number(serverRow.ms) : NaN;
  const outsideMs = timing.fetchMs - serverMs;
  const upMs = clock ? clock.serverReceivedAt - timing.sendEpoch : NaN;
  const downMs = clock ? timing.headersEpoch - clock.serverRespondedAt : NaN;
  const rt = timing.resource;
  const redirectVisible = rt && rt.redirectEnd > 0;
  const rows = [
    { 'крок': 'КЛІЄНТ: усього від виклику call() до результату', 'мс': msOrNa(timing.totalMs) },
    { 'крок': '  клієнт: підготовка до fetch (перевірки, сесія, JSON.stringify)', 'мс': msOrNa(timing.prepMs) },
    { 'крок': '  мережа + Apps Script: fetch → заголовки фінальної відповіді', 'мс': msOrNa(timing.fetchMs) },
    { 'крок': '    з них сервер: doPost (сума _perf, «усього на сервері»)', 'мс': msOrNa(serverMs) },
    { 'крок': '    з них поза doPost: мережа, запуск скрипта Google, 302, echo', 'мс': msOrNa(outsideMs) },
    { 'крок': '      оцінка*: POST → старт doPost (мережа + запуск середовища Apps Script)', 'мс': msOrNa(upMs) },
    { 'крок': '      оцінка*: кінець doPost → 302 → echo-GET на googleusercontent → заголовки', 'мс': msOrNa(downMs) },
    { 'крок': '      браузер: 302-редирект (Resource Timing)', 'мс': redirectVisible ? msOrNa(rt.redirectEnd - rt.startTime) : 'приховано браузером' },
    { 'крок': '      браузер: echo-запит після редиректу (Resource Timing)', 'мс': redirectVisible ? msOrNa(rt.responseEnd - rt.redirectEnd) : 'приховано браузером' },
    { 'крок': '  клієнт: завантаження тіла відповіді', 'мс': msOrNa(timing.bodyMs) },
    { 'крок': '  клієнт: JSON.parse', 'мс': msOrNa(timing.parseMs) }
  ];
  if (Array.isArray(perf)) {
    rows.push({ 'крок': 'СЕРВЕР (_perf, doPost):', 'мс': '' });
    perf.forEach(entry => rows.push({
      'крок': `  ${'  '.repeat(Number(entry.depth) || 0)}${entry.step}`,
      'мс': entry.ms === null ? '' : entry.ms,
      'від початку doPost, мс': entry.at
    }));
  } else {
    rows.push({ 'крок': 'СЕРВЕР: _perf відсутнє (деплой без діагностики?)', 'мс': '' });
  }
  console.groupCollapsed(`[perf] ${action} · клієнт ${msOrNa(timing.totalMs)} мс · сервер ${msOrNa(serverMs)} мс · поза doPost ${msOrNa(outsideMs)} мс`);
  console.table(rows);
  console.info('* Оцінка за годинниками ПК і сервера Google; якщо годинник ПК зсунутий, одне плече виходить «н/д» або завищеним. ' +
    'Сума двох оцінок завжди дорівнює рядку «поза doPost», який від годинника не залежить.');
  console.groupEnd();
}

// Третій аргумент { debug: true } (або data.debug === true) просить у бекенду поле _perf.
export async function call(action, data = {}, options = {}) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new TypeError('Параметри API мають бути об’єктом.');
  }
  const callStartedAt = performance.now();
  const debug = PAGE_DEBUG || (options && options.debug === true) || data.debug === true;
  if (Object.prototype.hasOwnProperty.call(data, 'debug')) {
    data = { ...data };
    delete data.debug;
  }
  const reservedFields = ['action', 'token'];
  const conflictingField = reservedFields.find(key => Object.prototype.hasOwnProperty.call(data, key));
  if (conflictingField) {
    const message = `Параметри запиту не можуть перекривати службове поле «${conflictingField}».`;
    console.error(`[API] ${message}`, data);
    throw new Error(message);
  }
  if (!API_URL || !/^https:\/\/.+\/exec(?:\?.*)?$/.test(API_URL)) {
    throw new Error('Спочатку вкажіть URL Apps Script у docs/config.js (адреса має закінчуватися на /exec).');
  }
  const session = getSession();
  const body = JSON.stringify({ ...data, token: session ? session.token : null, ...(debug ? { debug: true } : {}), action });
  const fetchStartedAt = performance.now();
  const sendEpoch = Date.now();
  let response;
  try {
    response = await fetch(API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain' },
      body
    });
  } catch (_) {
    throw new Error('Не вдалося з’єднатися з сервером. Перевірте інтернет і URL API.');
  }
  const headersAt = performance.now();
  const headersEpoch = Date.now();

  let result;
  let bodyReadAt = headersAt;
  try {
    const text = await response.text();
    bodyReadAt = performance.now();
    result = JSON.parse(text);
  } catch (_) {
    throw new Error('Сервер повернув неочікувану відповідь. Перевірте URL вебзастосунку Apps Script.');
  }
  if (debug) {
    const parsedAt = performance.now();
    printPerf(action, result, {
      totalMs: parsedAt - callStartedAt,
      prepMs: fetchStartedAt - callStartedAt,
      fetchMs: headersAt - fetchStartedAt,
      bodyMs: bodyReadAt - headersAt,
      parseMs: parsedAt - bodyReadAt,
      sendEpoch,
      headersEpoch,
      resource: resourceTimingFor(fetchStartedAt)
    });
  }
  if (!response.ok || result.ok === false) {
    const message = result.error || 'Не вдалося виконати запит.';
    if (action !== 'login' && isSessionError(message)) {
      clearSession();
      redirectToLogin();
    }
    const error = new Error(message);
    if (result.code) error.code = result.code;
    if (result.currentStatus) error.currentStatus = result.currentStatus;
    throw error;
  }
  return result;
}

export async function logout() {
  const session = getSession();
  try {
    if (session) await call('logout');
  } finally {
    clearSession();
  }
}
