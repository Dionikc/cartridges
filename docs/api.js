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

export async function call(action, data = {}) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new TypeError('Параметри API мають бути об’єктом.');
  }
  const reservedFields = ['action', 'token'];
  const conflictingField = reservedFields.find(key => Object.prototype.hasOwnProperty.call(data, key));
  if (conflictingField) {
    const message = `Параметри запиту не можуть перекривати службове поле «${conflictingField}».`;
    console.error(`[API] ${message}`, data);
    throw new Error(message);
  }
  if (!API_URL || !/^https:\/\/.+\/exec(?:\?.*)?$/.test(API_URL)) {
    throw new Error('Спочатку вкажіть URL Apps Script у frontend/config.js (адреса має закінчуватися на /exec).');
  }
  const session = getSession();
  let response;
  try {
    response = await fetch(API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify({ ...data, token: session ? session.token : null, action })
    });
  } catch (_) {
    throw new Error('Не вдалося з’єднатися з сервером. Перевірте інтернет і URL API.');
  }

  let result;
  try {
    result = await response.json();
  } catch (_) {
    throw new Error('Сервер повернув неочікувану відповідь. Перевірте URL вебзастосунку Apps Script.');
  }
  if (!response.ok || result.ok === false) {
    const message = result.error || 'Не вдалося виконати запит.';
    if (action !== 'login' && action !== 'getLoginUsers' && isSessionError(message)) {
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
