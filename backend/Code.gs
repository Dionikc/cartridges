const SHEETS = {
  prices: 'Довідник цін',
  departments: 'Відділи',
  cartridges: 'Картриджі',
  refills: 'Заправки',
  journal: 'Журнал',
  users: 'Користувачі',
  sessions: 'Сесії'
};
const HEADERS = {
  cartridges: ['ID', 'Найменування', 'Відділ', 'Дата реєстрації', 'Статус', 'Оновлено', 'Коментар'],
  sessions: ['Хеш токена', 'Користувач', 'Створено', 'Діє до', 'Остання активність']
};
const SESSION_DAYS = 90;
const SESSION_CACHE_SECONDS = 300;
const SESSION_ACTIVITY_UPDATE_MS = 60 * 60 * 1000;
const LISTS_CACHE_SECONDS = 300;
const LISTS_CACHE_KEY = 'app_lists_v2';
const CARTRIDGES_CACHE_SECONDS = 45;
const CARTRIDGES_CACHE_KEY = 'app_cartridges_v4';
const COUNTS_CACHE_SECONDS = 45;
const COUNTS_CACHE_KEY = 'app_counts_v3';
const DATA_VERSION_CACHE_KEY = 'app_data_version';
const HEADER_OK_CACHE_SECONDS = 600;
const STATS_CACHE_SECONDS = 180;
const STATS_CACHE_VERSION_PROPERTY = 'STATS_CACHE_VERSION';
const LOGIN_BLOCK_SECONDS = 600;
const LOGIN_MAX_FAILURES = 5;
const ID_WIDTH = 6;

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  if (DEBUG_TIMING || params.debug === 'true' || params.debug === '1') perfBegin_('GET', Date.now());
  return routeRequest_(params);
}

function doPost(e) {
  const receivedAt = Date.now();
  let payload = {};
  try {
    payload = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    // Заміри збираються лише при DEBUG_TIMING або для запиту з debug: true; інакше накладних витрат немає.
    if (DEBUG_TIMING || (payload && payload.debug === true)) {
      perfBegin_('POST', receivedAt);
      perf_.lines.push({ label: 'розбір JSON запиту', depth: 0, at: 0, ms: Date.now() - receivedAt });
    }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
      throw new Error('Тіло запиту має бути JSON-об’єктом.');
    }
  } catch (error) {
    return jsonResponse_({ ok: false, error: 'Некоректне тіло запиту: ' + error.message });
  }
  return routeRequest_(payload);
}

function routeRequest_(request) {
  try {
    const action = String(request.action || '').trim();
    perfLabel_(action);
    let result;
    if (action === 'login') result = login_(request);
    else {
      const session = perfTime_('перевірка сесії', function() { return requireSession_(request.token); });
      if (action === 'logout') result = logout_(session);
      else if (action === 'whoAmI') result = { ok: true, name: session.name };
      else if (action === 'getLists') result = getLists_();
      else if (action === 'getCounts') result = getCounts_();
      else if (action === 'issueMany') result = issueMany_(request, session.name);
      else if (action === 'undoMany') result = undoMany_(request, session.name);
      else if (action === 'getJournal') result = getJournal_(request);
      else if (action === 'getStats') result = getStats_(request);
      else if (action === 'getPriceList') result = getPriceList_();
      else if (action === 'savePriceItem') result = savePriceItem_(request, session.name);
      else if (action === 'getDepartments') result = getDepartments_();
      else if (action === 'saveDepartment') result = saveDepartment_(request, session.name);
      else if (action === 'listUsers') result = listUsers_();
      else if (action === 'saveUser') result = saveUser_(request, session.name);
      else if (action === 'registerCartridges') result = registerCartridges_(request);
      else if (action === 'getCartridge') result = getCartridge_(request);
      else if (action === 'listCartridges') result = listCartridges_(request);
      else if (action === 'scan') result = scan_(request, session.name);
      else if (action === 'undoLast') result = undoLast_(request, session.name);
      else if (action === 'editCartridge') result = editCartridge_(request, session.name);
      else if (action === 'updateComment') result = updateComment_(request, session.name);
      else if (action === 'getRefills') result = getRefills_(request);
      else throw new Error('Невідома дія: ' + action);
    }
    return jsonResponse_(withPerf_(result, request));
  } catch (error) {
    if (error && error.code === 'wrongStage') {
      return jsonResponse_(withPerf_({ ok: false, code: 'wrongStage', currentStatus: error.currentStatus, error: error.message }, request));
    }
    return jsonResponse_(withPerf_({ ok: false, error: safeErrorMessage_(error) }, request));
  } finally {
    perfEnd_();
  }
}

function jsonResponse_(value) {
  return perfTime_('JSON-відповідь (stringify)', function() {
    return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
  });
}

function safeErrorMessage_(error) {
  return error && error.message ? error.message : 'Внутрішня помилка сервера.';
}

// Один openById і один getSheetByName на аркуш у межах виконання: openById коштує сотні мс.
let spreadsheet_ = null;
const sheetsByName_ = {};

function getSpreadsheet_() {
  if (spreadsheet_) return spreadsheet_;
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Не налаштовано Script Property SPREADSHEET_ID.');
  spreadsheet_ = perfTime_('SpreadsheetApp.openById', function() { return SpreadsheetApp.openById(id); });
  return spreadsheet_;
}

function getSheet_(name) {
  if (sheetsByName_[name]) return sheetsByName_[name];
  const sheet = perfTime_('getSheetByName «' + name + '»', function() { return getSpreadsheet_().getSheetByName(name); });
  if (!sheet) throw new Error('Не знайдено аркуш «' + name + '».');
  sheetsByName_[name] = sheet;
  return sheet;
}

function values_(sheet) {
  const rows = sheet.getDataRange().getValues();
  return rows.length ? rows : [[]];
}

function bodyValues_(sheet, columnCount) {
  const lastRow = sheet.getLastRow();
  return lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, columnCount).getValues();
}

function activeValue_(value) {
  const normalized = String(value).trim().toLocaleLowerCase();
  return value === true || ['так', 'так.', 'yes', 'true', '1', 'активний', 'активна'].indexOf(normalized) !== -1;
}

function getActiveUserRows_() {
  return bodyValues_(getSheet_(SHEETS.users), 3).filter(function(row) {
    return String(row[0] || '').trim() && activeValue_(row[1]);
  });
}

function sha256_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return bytes.map(function(byte) {
    const unsigned = (byte + 256) % 256;
    return ('0' + unsigned.toString(16)).slice(-2);
  }).join('');
}

function newSessionToken_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function login_(request) {
  return withScriptLock_(function() {
    const cache = CacheService.getScriptCache();
    const accessCode = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE');
    const enteredName = String(request.name || '').trim();
    const normalizedName = enteredName.toLocaleLowerCase();
    const key = 'login_failures_' + sha256_(normalizedName);
    if (Number(cache.get(key + '_blocked_until') || 0) > Date.now()) {
      throw new Error('Вхід тимчасово заблоковано на 10 хвилин після невдалих спроб.');
    }

    const normalizedUsers = getActiveUserRows_();
    const userRow = normalizedName ? normalizedUsers.filter(function(row) {
      return String(row[0] || '').trim().toLocaleLowerCase() === normalizedName;
    })[0] : null;
    const codeIsValid = !accessCode || String(request.accessCode || '') === accessCode;
    if (!userRow || !codeIsValid) {
      const failures = Number(cache.get(key) || 0) + 1;
      if (failures >= LOGIN_MAX_FAILURES) {
        cache.put(key + '_blocked_until', String(Date.now() + LOGIN_BLOCK_SECONDS * 1000), LOGIN_BLOCK_SECONDS);
        cache.remove(key);
        throw new Error("Неправильне ім'я або код доступу. Вхід заблоковано на 10 хвилин.");
      }
      cache.put(key, String(failures), LOGIN_BLOCK_SECONDS);
      throw new Error("Неправильне ім'я або код доступу.");
    }

    const name = String(userRow[0]).trim();
    cache.remove(key);
    cache.remove(key + '_blocked_until');

    const now = new Date();
    const expires = new Date(now.getTime() + SESSION_DAYS * 24 * 60 * 60 * 1000);
    const token = newSessionToken_();
    const tokenHash = sha256_(token);
    const sessionSheet = getSheet_(SHEETS.sessions);
    ensureHeader_(sessionSheet, HEADERS.sessions);
    sessionSheet.appendRow([tokenHash, name, now, expires, now]);
    try {
      CacheService.getScriptCache().put('session_' + tokenHash, JSON.stringify({ name: name, expiresAt: expires.getTime() }), SESSION_CACHE_SECONDS);
    } catch (_) { /* The next protected request will validate the session from the sheet. */ }
    return { ok: true, token: token, name: name, expiresAt: expires.toISOString() };
  });
}

// Кеш сесії (5 хв) перевіряється на кожному запиті без LockService: це лише читання.
// Блокування береться тільки при промаху кешу, коли сесію звіряють з аркушем і, можливо, пишуть активність.
function requireSession_(token) {
  if (!token) throw new Error('Потрібна активна сесія.');
  const hash = sha256_(String(token));
  const cached = cachedSession_(hash);
  if (cached) return cached;
  return withScriptLock_(function() { return requireSessionFromSheet_(hash); });
}

function cachedSession_(hash) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'session_' + hash;
  const cachedValue = cache.get(cacheKey);
  if (!cachedValue) return null;
  try {
    const cachedSession = JSON.parse(cachedValue);
    if (cachedSession.name && Number(cachedSession.expiresAt) > Date.now()) {
      return { name: cachedSession.name, hash: hash };
    }
  } catch (_) {
    // Discard malformed cache values and validate the token against the sheet.
  }
  cache.remove(cacheKey);
  return null;
}

function requireSessionFromSheet_(hash) {
  const cached = cachedSession_(hash);
  if (cached) return cached;
  const cache = CacheService.getScriptCache();
  const cacheKey = 'session_' + hash;
  const now = new Date();

  const sheet = getSheet_(SHEETS.sessions);
  const rows = bodyValues_(sheet, 5);
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0]) !== hash) continue;
    const expires = rows[i][3] instanceof Date ? rows[i][3] : new Date(rows[i][3]);
    if (!expires || isNaN(expires.getTime()) || expires <= now) throw new Error('Сесія завершилася. Увійдіть знову.');
    const name = String(rows[i][1] || '').trim();
    const active = getActiveUserRows_().some(function(user) { return String(user[0]).trim() === name; });
    if (!active) throw new Error('Користувача вимкнено. Сесія недійсна.');
    const lastActivity = rows[i][4] instanceof Date ? rows[i][4] : new Date(rows[i][4]);
    const activityIsOld = !lastActivity || isNaN(lastActivity.getTime()) || now.getTime() - lastActivity.getTime() >= SESSION_ACTIVITY_UPDATE_MS;
    const expiryNeedsRefresh = expires.getTime() - now.getTime() <= 30 * 24 * 60 * 60 * 1000;
    let currentExpiry = expires;
    if (activityIsOld) {
      currentExpiry = new Date(now.getTime() + SESSION_DAYS * 24 * 60 * 60 * 1000);
      sheet.getRange(i + 2, 4, 1, 2).setValues([[currentExpiry, now]]);
    } else if (expiryNeedsRefresh) {
      currentExpiry = new Date(now.getTime() + SESSION_DAYS * 24 * 60 * 60 * 1000);
      sheet.getRange(i + 2, 4).setValue(currentExpiry);
    }
    cache.put(cacheKey, JSON.stringify({ name: name, expiresAt: currentExpiry.getTime() }), SESSION_CACHE_SECONDS);
    return { name: name, row: i + 2, hash: hash };
  }
  throw new Error('Недійсна сесія. Увійдіть знову.');
}

function logout_(session) {
  return withScriptLock_(function() {
    CacheService.getScriptCache().remove('session_' + session.hash);
    const sheet = getSheet_(SHEETS.sessions);
    const rows = bodyValues_(sheet, 5);
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]) === session.hash) {
        sheet.deleteRow(i + 2);
        return { ok: true };
      }
    }
    throw new Error('Сесію вже завершено.');
  });
}

function withScriptLock_(callback) {
  const lock = LockService.getScriptLock();
  perfTime_('LockService.waitLock', function() { lock.waitLock(30000); });
  try { return perfTime_('робота під локом', callback); }
  finally { perfTime_('LockService.releaseLock', function() { lock.releaseLock(); }); }
}

function ensureHeader_(sheet, expected) {
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, expected.length).setValues([expected]);
  const actual = sheet.getRange(1, 1, 1, expected.length).getValues()[0];
  if (expected.some(function(value, index) { return String(actual[index]).trim() !== value; })) {
    throw new Error('Неправильні заголовки аркуша «' + sheet.getName() + '».');
  }
  if (sheet.getName() === SHEETS.cartridges) sheet.getRange('A:A').setNumberFormat('@');
  else if (sheet.getName() === SHEETS.refills) sheet.getRange('B:B').setNumberFormat('@');
  else if (sheet.getName() === SHEETS.journal) sheet.getRange('B:B').setNumberFormat('@');
}

// Для гарячого шляху реєстрації: перевірка заголовків кешується на 10 хв.
// Колонку ID нових рядків викликач сам форматує як текст перед записом.
function ensureHeaderCached_(sheet, expected) {
  const cache = CacheService.getScriptCache();
  const key = 'header_ok_' + sheet.getName();
  if (cache.get(key) === expected.join('|')) return;
  ensureHeader_(sheet, expected);
  try { cache.put(key, expected.join('|'), HEADER_OK_CACHE_SECONDS); } catch (_) { /* Optional. */ }
}

function normalizeId_(raw) {
  let value = String(raw === null || raw === undefined ? '' : raw);
  const query = value.match(/[?&]c=([^&#]+)/i);
  if (query) { try { value = decodeURIComponent(query[1].replace(/\+/g, ' ')); } catch (_) { value = query[1]; } }
  value = value.replace(/\s+/g, '');
  value = value.replace(/^CRT-/i, '');
  return /^\d+$/.test(value) ? value.padStart(ID_WIDTH, '0') : value;
}

function getLists_() {
  const data = getDirectoryLists_();
  return {
    ok: true,
    prices: data.prices.filter(function(row) { return row.active; }).map(function(row) {
      return { name: row.name, refill: row.refill, service: row.service, refillAndService: row.refillAndService };
    }),
    departments: data.departments.filter(function(row) { return row.active; }).map(function(row) { return row.name; })
  };
}

function directoryActiveValue_(value) {
  return value === '' || value === null || value === undefined || activeValue_(value);
}

function getDirectoryLists_() {
  const cache = CacheService.getScriptCache();
  const cached = perfTime_('CacheService.get довідників', function() { return cache.get(LISTS_CACHE_KEY); });
  perfNote_(cached ? 'довідники: кеш HIT' : 'довідники: кеш MISS → читання аркушів');
  if (cached) {
    try {
      const parsed = JSON.parse(cached);
      if (parsed && parsed.prices && parsed.departments && parsed.prices.every(function(row) { return Object.prototype.hasOwnProperty.call(row, 'active'); })) return parsed;
    } catch (_) { /* Refresh a malformed or old cache value. */ }
    cache.remove(LISTS_CACHE_KEY);
  }
  const prices = perfTime_('читання «Довідник цін»', function() { return bodyValues_(getSheet_(SHEETS.prices), 5); }).filter(function(row) {
    return String(row[0] || '').trim();
  }).map(function(row) {
    return { name: String(row[0]).trim(), refill: row[1], service: row[2], refillAndService: row[3], active: directoryActiveValue_(row[4]) };
  });
  const departments = perfTime_('читання «Відділи»', function() { return bodyValues_(getSheet_(SHEETS.departments), 2); }).filter(function(row) { return String(row[0] || '').trim(); })
    .map(function(row) { return { name: String(row[0]).trim(), active: directoryActiveValue_(row[1]) }; });
  const result = { prices: prices, departments: departments };
  perfTime_('CacheService.put довідників', function() {
    try { cache.put(LISTS_CACHE_KEY, JSON.stringify(result), LISTS_CACHE_SECONDS); } catch (_) { /* Return uncached lists if the cache is full. */ }
  });
  return result;
}

function getPriceList_() {
  return { ok: true, items: getDirectoryLists_().prices };
}

function getDepartments_() {
  return { ok: true, departments: getDirectoryLists_().departments };
}

function listUsers_() {
  return { ok: true, users: bodyValues_(getSheet_(SHEETS.users), 3).filter(function(row) { return String(row[0] || '').trim(); }).map(function(row) {
    return { name: String(row[0]).trim(), active: activeValue_(row[1]), createdAt: row[2] };
  }) };
}

function ensureDirectoryHeader_(sheet, expected) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, expected.length).setValues([expected]);
    return;
  }
  const actual = sheet.getRange(1, 1, 1, expected.length).getValues()[0];
  for (let i = 0; i < expected.length; i++) {
    const value = String(actual[i] || '').trim();
    if (value && value !== expected[i]) throw new Error('Неправильні заголовки аркуша «' + sheet.getName() + '».');
    if (!value) sheet.getRange(1, i + 1).setValue(expected[i]);
  }
}

function appendDirectoryJournal_(action, comment, userName) {
  appendJournal_({ at: new Date(), id: '—', action: action, before: '', after: '', user: userName, comment: comment, source: 'довідник' });
}

function parseWorkPrices_(workPrices) {
  const names = ['Заправка', 'Обслуговування', 'Заправка+Обслуговування'];
  if (!workPrices || typeof workPrices !== 'object') throw new Error('Вкажіть ціни для всіх типів роботи.');
  return names.map(function(name) {
    const raw = workPrices[name];
    if (raw === '' || raw === null || raw === undefined || !isFinite(Number(raw)) || Number(raw) < 0) throw new Error('Ціна «' + name + '» має бути числом не менше нуля.');
    return Number(raw);
  });
}

function savePriceItem_(request, userName) {
  return withScriptLock_(function() {
    const name = String(request.name || '').trim();
    if (!name) throw new Error('Найменування обов’язкове.');
    const sheet = getSheet_(SHEETS.prices);
    ensureDirectoryHeader_(sheet, ['Найменування', 'Заправка', 'Обслуговування', 'Заправка+Обслуговування', 'Активний']);
    const rows = bodyValues_(sheet, 5);
    let index = rows.findIndex(function(row) { return String(row[0] || '').trim() === name; });
    const isNew = index < 0;
    if (!isNew && rows.slice(index + 1).some(function(row) { return String(row[0] || '').trim() === name; })) throw new Error('У довіднику вже є дубль цього найменування.');
    const old = isNew ? null : rows[index];
    const prices = request.workPrices === undefined && old ? [old[1], old[2], old[3]] : parseWorkPrices_(request.workPrices);
    const active = request.active === undefined ? (old ? directoryActiveValue_(old[4]) : true) : request.active === true || String(request.active).toLowerCase() === 'true';
    const notes = [];
    if (isNew) {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, 5).setValues([[name, prices[0], prices[1], prices[2], active]]);
      notes.push('додано найменування «' + name + '»');
      index = rows.length;
    } else {
      const labels = ['Заправка', 'Обслуговування', 'Заправка+Обслуговування'];
      labels.forEach(function(label, i) { if (Number(old[i + 1]) !== prices[i]) notes.push('ціна ' + label + ' ' + old[i + 1] + ' -> ' + prices[i]); });
      if (directoryActiveValue_(old[4]) !== active) notes.push('активність ' + (directoryActiveValue_(old[4]) ? 'так' : 'ні') + ' -> ' + (active ? 'так' : 'ні'));
      if (notes.length) sheet.getRange(index + 2, 2, 1, 4).setValues([[prices[0], prices[1], prices[2], active]]);
    }
    if (notes.length) {
      appendDirectoryJournal_('Довідник', notes.join('; '), userName);
      invalidateDirectoryCaches_();
    }
    return { ok: true, item: { name: name, refill: prices[0], service: prices[1], refillAndService: prices[2], active: active } };
  });
}

function saveDepartment_(request, userName) {
  return withScriptLock_(function() {
    const name = String(request.name || '').trim();
    if (!name) throw new Error('Назва відділу обов’язкова.');
    const sheet = getSheet_(SHEETS.departments);
    ensureDirectoryHeader_(sheet, ['Назва', 'Активний']);
    const rows = bodyValues_(sheet, 2);
    const index = rows.findIndex(function(row) { return String(row[0] || '').trim() === name; });
    const isNew = index < 0;
    const active = request.active === undefined ? true : request.active === true || String(request.active).toLowerCase() === 'true';
    if (isNew) sheet.getRange(sheet.getLastRow() + 1, 1, 1, 2).setValues([[name, active]]);
    else if (directoryActiveValue_(rows[index][1]) !== active) sheet.getRange(index + 2, 2).setValue(active);
    else return { ok: true, department: { name: name, active: active } };
    appendDirectoryJournal_('Довідник', isNew ? 'додано відділ «' + name + '»' : 'активність відділу «' + name + '»: ' + (active ? 'увімкнено' : 'архівовано'), userName);
    invalidateDirectoryCaches_();
    return { ok: true, department: { name: name, active: active } };
  });
}

function saveUser_(request, userName) {
  return withScriptLock_(function() {
    const name = String(request.name || '').trim();
    if (!name) throw new Error('Ім’я користувача обов’язкове.');
    if (request.active === undefined) throw new Error('Вкажіть, чи має користувач бути активним.');
    const active = request.active === true || String(request.active).toLowerCase() === 'true';
    const sheet = getSheet_(SHEETS.users);
    const rows = bodyValues_(sheet, 3);
    const index = rows.findIndex(function(row) { return String(row[0] || '').trim().toLocaleLowerCase() === name.toLocaleLowerCase(); });
    const isNew = index < 0;
    if (!isNew && String(rows[index][0]).trim() !== name) throw new Error('Ім’я користувача вже зайняте (без урахування регістру).');
    if (isNew) sheet.getRange(sheet.getLastRow() + 1, 1, 1, 3).setValues([[name, active, new Date()]]);
    else if (directoryActiveValue_(rows[index][1]) !== active) sheet.getRange(index + 2, 2).setValue(active);
    else return { ok: true, user: { name: String(rows[index][0]).trim(), active: active, createdAt: rows[index][2] } };
    if (!active) invalidateUserSessionCache_(name);
    appendDirectoryJournal_('Користувач', isNew ? 'додано користувача «' + name + '»' : 'користувача «' + name + '» ' + (active ? 'увімкнено' : 'вимкнено'), userName);
    invalidateDirectoryCaches_();
    return { ok: true, user: { name: name, active: active, createdAt: isNew ? new Date() : rows[index][2] } };
  });
}

function invalidateUserSessionCache_(name) {
  const cache = CacheService.getScriptCache();
  bodyValues_(getSheet_(SHEETS.sessions), 5).forEach(function(row) {
    if (String(row[1] || '').trim().toLocaleLowerCase() === name.toLocaleLowerCase() && row[0]) cache.remove('session_' + row[0]);
  });
}

function invalidateDirectoryCaches_() {
  const cache = CacheService.getScriptCache();
  cache.remove(LISTS_CACHE_KEY);
  invalidateCartridgeListCache_();
}

function getJournal_(request) {
  const sheet = getSheet_(SHEETS.journal);
  const lastRow = sheet.getLastRow();
  const limit = Math.min(500, Math.max(1, Math.floor(Number(request.limit) || 100)));
  const offset = Math.max(0, Math.floor(Number(request.offset) || 0));
  const from = optionalJournalFilter_(request.from);
  const to = optionalJournalFilter_(request.to);
  const idFilter = optionalJournalFilter_(request.id);
  const userFilter = optionalJournalFilter_(request.user);
  const sourceFilter = optionalJournalFilter_(request.source);
  const actionFilter = optionalJournalFilter_(request.actionFilter);
  const departmentFilter = optionalJournalFilter_(request.department);
  // Відділення в Журналі не зберігається: беремо його з «Картриджі» за ID (одна карта на запит).
  const departmentById = cartridgeDepartmentsById_();
  if (from && !/^\d{4}-\d{2}-\d{2}$/.test(from)) throw new Error('Некоректна дата «від».');
  if (to && !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('Некоректна дата «до».');
  if ((from && isNaN(new Date(from).getTime())) || (to && isNaN(new Date(to).getTime()))) throw new Error('Некоректна дата фільтра.');
  const matches = [];
  let end = lastRow;
  const chunkSize = 500;
  while (end >= 2 && matches.length < offset + limit + 1) {
    const start = Math.max(2, end - chunkSize + 1);
    const rows = sheet.getRange(start, 1, end - start + 1, JOURNAL_HEADERS.length).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const row = rows[i];
      const at = toDate_(row[0]);
      const day = at ? Utilities.formatDate(at, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '';
      if (from && (!day || day < from)) continue;
      if (to && (!day || day > to)) continue;
      if (idFilter && normalizeId_(row[1]) !== normalizeId_(idFilter)) continue;
      if (userFilter && String(row[5] || '').trim().toLocaleLowerCase() !== userFilter.toLocaleLowerCase()) continue;
      if (sourceFilter && String(row[7] || '').trim() !== sourceFilter) continue;
      const actionName = displayActionName_(row[2]);
      if (actionFilter && actionName !== displayActionName_(actionFilter)) continue;
      const entryId = normalizeId_(row[1]);
      const department = departmentById[entryId] || '';
      if (departmentFilter && department !== departmentFilter) continue;
      matches.push({ at: row[0], id: entryId, department: department, action: actionName, statusBefore: row[3], statusAfter: row[4], user: row[5], comment: row[6], source: row[7] });
      if (matches.length >= offset + limit + 1) break;
    }
    end = start - 1;
  }
  return { ok: true, entries: matches.slice(offset, offset + limit), hasMore: matches.length > offset + limit || end >= 2 };
}

// Карта «ID → Відділ». Спершу кеш listCartridges (без звернення до Таблиці),
// інакше одне пакетне читання колонок ID…Відділ аркуша «Картриджі».
function cartridgeDepartmentsById_() {
  const map = {};
  const cached = CacheService.getScriptCache().get(CARTRIDGES_CACHE_KEY);
  if (cached) {
    try {
      (JSON.parse(cached).cartridges || []).forEach(function(item) {
        const id = normalizeId_(item.id);
        if (id && map[id] === undefined) map[id] = String(item.department || '').trim();
      });
      return map;
    } catch (_) { /* Fall back to the sheet. */ }
  }
  bodyValues_(getSheet_(SHEETS.cartridges), 3).forEach(function(row) {
    const id = normalizeId_(row[0]);
    if (id && map[id] === undefined) map[id] = String(row[2] || '').trim();
  });
  return map;
}

function optionalJournalFilter_(value) {
  return value === null || value === undefined ? '' : String(value).trim();
}

function displayActionName_(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  const lower = raw.toLocaleLowerCase();
  if (/^(?:скасування|скасовано)/i.test(raw)) return 'Скасування';
  if (/зміна коментаря/i.test(raw)) return 'Зміна коментаря';
  if (/масова видача/i.test(raw)) return 'Масова видача';
  if (/ручна правка/i.test(raw)) return 'Ручна правка';
  if (/довідник/i.test(raw)) return 'Довідник';
  if (/користувач/i.test(raw)) return 'Користувач';
  const code = lower.match(/^(?:(?:scan|скан)\s+)?(?:етап\s*)?([абвг])(?:\s|$|[—–:-])/i);
  if (code) return ({ а: 'Прийом', б: 'Відправка на заправку', в: 'Прийом із заправки', г: 'Видача' })[code[1]];
  if (/відправк|відправлен/i.test(lower)) return 'Відправка на заправку';
  if (/прийом\s+із\s+заправк|повернен/i.test(lower)) return 'Прийом із заправки';
  if (/видач/i.test(lower)) return 'Видача';
  return raw;
}

function testGetJournalFilters() {
  const baseline = getJournal_({ limit: 100, offset: 0 });
  const sample = (baseline.entries || []).filter(function(entry) {
    return entry.at && entry.id && entry.department && entry.user && entry.source && entry.action;
  })[0];
  if (!sample) throw new Error('Для тесту потрібен хоча б один запис Журналу з усіма фільтрованими полями.');
  const day = Utilities.formatDate(toDate_(sample.at), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const filters = [
    { from: day }, { to: day }, { id: String(sample.id) }, { user: String(sample.user) },
    { source: String(sample.source) }, { actionFilter: String(sample.action) }, { department: String(sample.department) }
  ];
  filters.forEach(function(filter) { assertJournalQueryMatches_(filter); });
  assertJournalQueryMatches_({
    from: day, to: day, id: String(sample.id), user: String(sample.user),
    source: String(sample.source), actionFilter: String(sample.action), department: String(sample.department)
  });

  const emptyFilters = getJournal_({ from: '', to: '', id: '', user: '', source: '', actionFilter: '', department: '', limit: 100, offset: 0 });
  assertEqual_(JSON.stringify(emptyFilters.entries.map(function(entry) { return [entry.at, entry.id, entry.action]; })),
    JSON.stringify(baseline.entries.map(function(entry) { return [entry.at, entry.id, entry.action]; })), 'Порожні фільтри як відсутні');
  Logger.log('OK: Журнал без фільтрів, кожен фільтр окремо, усі фільтри разом і порожні фільтри.');
}

function assertJournalQueryMatches_(filters) {
  const result = getJournal_(Object.assign({ limit: 100, offset: 0 }, filters));
  (result.entries || []).forEach(function(entry) {
    if (filters.id && String(entry.id).trim() !== String(filters.id).trim()) throw new Error('Фільтр ID не застосовано.');
    if (filters.user && String(entry.user).trim().toLocaleLowerCase() !== String(filters.user).trim().toLocaleLowerCase()) throw new Error('Фільтр користувача не застосовано.');
    if (filters.source && String(entry.source).trim() !== String(filters.source).trim()) throw new Error('Фільтр джерела не застосовано.');
    if (filters.actionFilter && String(entry.action).trim() !== String(filters.actionFilter).trim()) throw new Error('Фільтр дії не застосовано.');
    if (filters.department && String(entry.department).trim() !== String(filters.department).trim()) throw new Error('Фільтр відділення не застосовано.');
    const day = Utilities.formatDate(toDate_(entry.at), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (filters.from && day < filters.from) throw new Error('Фільтр дати «від» не застосовано.');
    if (filters.to && day > filters.to) throw new Error('Фільтр дати «до» не застосовано.');
  });
}

function registerCartridges_(request) {
  return withScriptLock_(function() {
    const name = String(request.name || '').trim();
    const department = String(request.department || '').trim();
    const comment = String(request.comment || '').trim();
    const qty = Number(request.qty);
    if (!name) throw new Error('Найменування обов’язкове.');
    if (!department) throw new Error('Відділ обов’язковий.');
    if (comment.length > 100) throw new Error('Коментар має містити не більше 100 символів.');
    if (!Number.isInteger(qty) || qty < 1) throw new Error('Кількість має бути додатним цілим числом.');

    // Довідники беруться з CacheService (getDirectoryLists_), аркуші читаються лише при промаху кешу.
    const lists = perfTime_('довідники (getLists_)', getLists_);
    if (!lists.prices.some(function(item) { return item.name === name; })) throw new Error('Найменування відсутнє у довіднику цін.');
    if (lists.departments.indexOf(department) === -1) throw new Error('Відділ відсутній у довіднику відділів.');

    const properties = PropertiesService.getScriptProperties();
    const sheet = getSheet_(SHEETS.cartridges);
    perfTime_('перевірка заголовків «Картриджі»', function() { ensureHeaderCached_(sheet, HEADERS.cartridges); });
    const lastCartridgeRow = perfTime_('getLastRow «Картриджі»', function() { return sheet.getLastRow(); });
    // Одне пакетне читання колонки ID: страховка, якщо лічильник відстав від ручних правок аркуша.
    const existingIds = perfTime_('читання колонки ID «Картриджі» (' + Math.max(lastCartridgeRow - 1, 0) + ' рядків)', function() {
      return lastCartridgeRow < 2 ? [] : sheet.getRange(2, 1, lastCartridgeRow - 1, 1).getValues();
    });
    const storedCounter = perfTime_('читання лічильника (Script Properties)', function() { return properties.getProperty('CARTRIDGE_COUNTER'); });
    let counter = storedCounter === null ? 0 : Number(storedCounter);
    if (!Number.isSafeInteger(counter) || counter < 0) throw new Error('Некоректний лічильник ID у Script Properties.');
    existingIds.forEach(function(row) {
      const normalized = normalizeId_(row[0]);
      if (/^\d+$/.test(normalized)) counter = Math.max(counter, Number(normalized));
    });
    const now = new Date();
    const ids = [];
    const rows = [];
    const cartridges = [];
    for (let i = 1; i <= qty; i++) {
      const id = normalizeId_(String(counter + i));
      const cartridge = { id: id, name: name, department: department, registeredAt: now, status: 'на складі', comment: comment };
      ids.push(id);
      cartridges.push(cartridge);
      rows.push([id, name, department, now, 'на складі', now, comment]);
    }
    const firstRow = Math.max(lastCartridgeRow, 1) + 1;
    perfNote_('qty=' + qty);
    perfTime_('setNumberFormat @ для нових ID', function() { sheet.getRange(firstRow, 1, rows.length, 1).setNumberFormat('@'); });
    perfTime_('setValues нових рядків', function() { sheet.getRange(firstRow, 1, rows.length, HEADERS.cartridges.length).setValues(rows); });
    perfTime_('запис лічильника (Script Properties)', function() { properties.setProperty('CARTRIDGE_COUNTER', String(counter + qty)); });
    invalidateCartridgeListCache_();
    const newRows = {};
    ids.forEach(function(newId, index) { newRows[newId] = firstRow + index; });
    perfTime_('кеш «ID → рядок» для нових картриджів', function() { rememberCartridgeRows_(newRows); });
    return { ok: true, ids: ids, cartridges: cartridges };
  });
}

function rowToCartridge_(row) {
  const status = normalizedStatus_(row[4]);
  return { id: normalizeId_(row[0]), name: row[1], department: row[2], registeredAt: row[3], status: status, updatedAt: row[5], comment: row[6] };
}

function getCartridge_(request) {
  const id = normalizeId_(request.id);
  if (!id) throw new Error('ID обов’язковий.');
  const row = findCartridge_(getSheet_(SHEETS.cartridges), id);
  if (!row) throw new Error('Картридж не знайдено.');
  const refillRows = bodyValues_(getSheet_(SHEETS.refills), REFILL_HEADERS.length);
  const cycles = refillRows.filter(function(item) {
    return normalizeId_(item[1]) === id;
  }).map(rowToCycle_);
  const history = bodyValues_(getSheet_(SHEETS.journal), JOURNAL_HEADERS.length).filter(function(item) {
    return normalizeId_(item[1]) === id;
  }).map(function(item) {
    return { at: item[0], action: item[2], statusBefore: item[3], statusAfter: item[4], user: item[5], comment: item[6], source: item[7] };
  }).reverse();
  return { ok: true, cartridge: rowToCartridge_(row.row), cycles: cycles, currentCycle: cycles.length ? cycles[cycles.length - 1] : null, history: history };
}

function listCartridges_(request) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CARTRIDGES_CACHE_KEY);
  if (cached) {
    try { return JSON.parse(cached); } catch (_) { cache.remove(CARTRIDGES_CACHE_KEY); }
  }

  const versionBefore = cache.get(DATA_VERSION_CACHE_KEY);
  const cartridgeRows = bodyValues_(getSheet_(SHEETS.cartridges), HEADERS.cartridges.length);
  const refillRows = bodyValues_(getSheet_(SHEETS.refills), REFILL_HEADERS.length);
  const latestCycleById = {};
  const refillCountById = {};
  refillRows.forEach(function(row) {
    const id = normalizeId_(row[1]);
    if (id) {
      latestCycleById[id] = rowToCycle_(row);
      refillCountById[id] = (refillCountById[id] || 0) + 1;
    }
  });
  const cartridges = cartridgeRows.filter(function(row) { return Boolean(row[0]); }).map(function(row) {
    const item = rowToCartridge_(row);
    const cycle = latestCycleById[normalizeId_(item.id)] || {};
    item.refillCount = refillCountById[normalizeId_(item.id)] || 0;
    item.receivedAt = cycle.receivedAt || '';
    item.sentAt = cycle.sentAt || '';
    item.workType = cycle.workType || '';
    item.price = cycle.price === undefined ? '' : cycle.price;
    item.returnedAt = cycle.returnedAt || '';
    item.issuedAt = cycle.issuedAt || '';
    return item;
  });
  // total — загальна кількість карток (уся відповідь одна, пагінація по 100 рядків лише на фронтенді).
  const result = { ok: true, total: cartridges.length, cartridges: cartridges };
  // Кешуємо лише якщо під час читання не було запису; лічильники кладемо з тих самих рядків,
  // тому значки й списки ніколи не розходяться.
  if (cache.get(DATA_VERSION_CACHE_KEY) === versionBefore) {
    try {
      cache.putAll({
        [CARTRIDGES_CACHE_KEY]: JSON.stringify(result),
        [COUNTS_CACHE_KEY]: JSON.stringify(countsFromRows_(cartridgeRows, 0, 4))
      }, CARTRIDGES_CACHE_SECONDS);
    } catch (_) { /* Large lists are returned uncached. */ }
  }
  return result;
}

function rowToCycle_(row) {
  return {
    cycleId: row[0], id: normalizeId_(row[1]), name: row[2], department: row[3], receivedAt: row[4],
    sentAt: row[5], workType: row[6], price: row[7], returnedAt: row[8], issuedAt: row[9],
    user: row[10], comment: row[11]
  };
}

// Кеш списку карток і кеш getCounts скидаються завжди разом і змінюють версію даних,
// щоб читання, що перетнулося із записом, не поклало в кеш застарілі значення.
function invalidateCartridgeListCache_() {
  const cache = CacheService.getScriptCache();
  cache.removeAll([CARTRIDGES_CACHE_KEY, COUNTS_CACHE_KEY]);
  cache.put(DATA_VERSION_CACHE_KEY, String(Date.now()) + Math.random(), 21600);
}

// Єдине правило підрахунку для getCounts і listCartridges (та countsFromCartridges у nav.js):
// рядки без ID не рахуються, статус обрізається, застаріле «зареєстровано» = «на складі».
function countsFromRows_(rows, idIndex, statusIndex) {
  const counts = { stock: 0, work: 0, ready: 0, issued: 0, total: 0 };
  rows.forEach(function(row) {
    if (!String(row[idIndex] || '').trim()) return;
    const status = normalizedStatus_(row[statusIndex]);
    if (!status) return;
    counts.total++;
    if (status === 'на складі') counts.stock++;
    else if (status === 'на заправці') counts.work++;
    else if (status === 'заправлений на складі') counts.ready++;
    else if (status === 'виданий') counts.issued++;
  });
  return counts;
}

function getCounts_() {
  return Object.assign({ ok: true }, getCountsValues_());
}

function getCountsValues_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(COUNTS_CACHE_KEY);
  if (cached) {
    try { return JSON.parse(cached); }
    catch (_) { cache.remove(COUNTS_CACHE_KEY); }
  }
  const versionBefore = cache.get(DATA_VERSION_CACHE_KEY);
  // Одне читання колонок A:E (ID і Статус), щоб рахувати ті самі рядки, що й listCartridges.
  const counts = countsFromRows_(bodyValues_(getSheet_(SHEETS.cartridges), 5), 0, 4);
  if (cache.get(DATA_VERSION_CACHE_KEY) === versionBefore) {
    try { cache.put(COUNTS_CACHE_KEY, JSON.stringify(counts), COUNTS_CACHE_SECONDS); }
    catch (_) { /* Return the fresh counts even when CacheService is unavailable. */ }
  }
  return counts;
}

function migrateRegisteredToStock() {
  return withScriptLock_(function() {
    const sheet = getSheet_(SHEETS.cartridges);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { migrated: 0 };
    const statusAndUpdated = sheet.getRange(2, 5, lastRow - 1, 2).getValues();
    let migrated = 0;
    const now = new Date();
    statusAndUpdated.forEach(function(row) {
      if (String(row[0] || '').trim() === 'зареєстровано') {
        row[0] = 'на складі';
        row[1] = now;
        migrated++;
      }
    });
    if (migrated) {
      sheet.getRange(2, 5, statusAndUpdated.length, 2).setValues(statusAndUpdated);
      invalidateCartridgeListCache_();
    }
    return { migrated: migrated };
  });
}

const DEDUP_SECONDS = 5;
const WORK_TYPES = ['Заправка', 'Обслуговування', 'Заправка+Обслуговування'];
const CARTRIDGE_STATUSES = ['на складі', 'на заправці', 'заправлений на складі', 'виданий'];
const REFILL_HEADERS = ['ID циклу', 'ID', 'Найменування', 'Відділ', 'Дата прийому', 'Дата відправки', 'Тип роботи', 'Ціна', 'Дата повернення', 'Дата видачі', 'Користувач', 'Коментар'];
const JOURNAL_HEADERS = ['Час', 'ID', 'Дія', 'Статус до', 'Статус після', 'Користувач', 'Коментар', 'Джерело'];
const SCAN_STAGES = {
  B: { action: 'Відправка на заправку', before: ['на складі', 'виданий'], after: 'на заправці', next: 'В' },
  C: { action: 'Прийом із заправки', before: ['на заправці'], after: 'заправлений на складі', next: 'Г' },
  D: { action: 'Видача', before: ['заправлений на складі'], after: 'виданий', next: 'Б' }
};

// Визначає етап скану за рядком картриджа. Лише читає; ті самі перевірки й повідомлення, що й раніше.
function planScan_(cartridge, request) {
  const rawStatus = String(cartridge.row[4] || '');
  const currentStatus = rawStatus === 'зареєстровано' ? 'на складі' : rawStatus;
  const stageKey = currentStatus === 'на складі' || currentStatus === 'виданий' ? 'B' :
    currentStatus === 'на заправці' ? 'C' : currentStatus === 'заправлений на складі' ? 'D' : '';
  if (!stageKey) throw new Error('Для поточного статусу немає етапу сканування.');
  const stage = SCAN_STAGES[stageKey];

  const expectedStages = { Б: 'B', В: 'C', Г: 'D', B: 'B', C: 'C', D: 'D' };
  if (request.expectStage !== undefined && request.expectStage !== '') {
    const expectedKey = expectedStages[String(request.expectStage).trim()];
    if (!expectedKey) throw new Error('Невідомий очікуваний етап.');
    if (expectedKey !== stageKey) {
      const error = new Error('Очікувався етап ' + String(request.expectStage) + ', поточний статус: ' + currentStatus + '.');
      error.code = 'wrongStage';
      error.currentStatus = currentStatus;
      throw error;
    }
  }

  if (stageKey === 'B' && !scanHasWorkType_(request)) {
    return {
      stageKey: stageKey, stage: stage, currentStatus: currentStatus,
      response: {
        ok: true, needWorkType: true, prices: pricesForName_(String(cartridge.row[1]).trim()),
        name: String(cartridge.row[1] || ''), department: String(cartridge.row[2] || ''), comment: String(cartridge.row[6] || '')
      }
    };
  }
  let workPrice;
  if (stageKey === 'B') {
    const workType = String(request.workType).trim();
    if (WORK_TYPES.indexOf(workType) === -1) throw new Error('Невідомий тип роботи.');
    workPrice = priceForWorkType_(String(cartridge.row[1]).trim(), workType);
  }
  return { stageKey: stageKey, stage: stage, currentStatus: currentStatus, workPrice: workPrice, response: null };
}

function scanHasWorkType_(request) {
  return !(request.workType === undefined || String(request.workType).trim() === '');
}

// Поточна версія даних картриджів (змінюється в invalidateCartridgeListCache_ кожним записом під локом).
function currentDataVersion_() {
  const cache = CacheService.getScriptCache();
  let version = cache.get(DATA_VERSION_CACHE_KEY);
  if (!version) {
    version = 'init-' + Date.now() + Math.random();
    try { cache.put(DATA_VERSION_CACHE_KEY, version, 21600); } catch (_) { return null; }
  }
  return version;
}

function scan_(request, userName) {
  const id = normalizeId_(request.id);
  if (!id) throw new Error('ID обов’язковий.');
  // Відкриття таблиці й аркушів лише читає — робимо до лока, щоб не тримати лок під час openById.
  const cartridgeSheet = getSheet_(SHEETS.cartridges);
  const refillSheet = getSheet_(SHEETS.refills);
  getSheet_(SHEETS.journal);

  // Перший скан етапу Б (без типу роботи) нічого не пише: відповідь needWorkType дається без LockService.
  // Для фіксованих режимів «Повернення»/«Видача» попереднє читання пропускаємо — там завжди буде запис.
  let preRead = null;
  const expect = String(request.expectStage === undefined ? '' : request.expectStage).trim();
  if (!scanHasWorkType_(request) && ['В', 'Г', 'C', 'D'].indexOf(expect) === -1) {
    const version = currentDataVersion_();
    const cartridge = findCartridge_(cartridgeSheet, id);
    if (!cartridge) throw new Error('Картридж не знайдено.');
    const plan = planScan_(cartridge, request);
    if (plan.response) return plan.response;
    preRead = { cartridge: cartridge, version: version, at: Date.now() };
  }

  const lockRequestedAt = Date.now();
  const result = withScriptLock_(function() {
    // Повторне читання не потрібне, якщо після попереднього читання ніхто не писав (версія та сама)
    // і очікування лока було коротким. Інакше читаємо рядок заново, як і раніше.
    let cartridge = null;
    if (preRead && preRead.version && Date.now() - lockRequestedAt < 2000 &&
        CacheService.getScriptCache().get(DATA_VERSION_CACHE_KEY) === preRead.version) {
      cartridge = preRead.cartridge;
      perfNote_('рядок картриджа з попереднього читання (дані не змінювались)');
    } else {
      cartridge = findCartridge_(cartridgeSheet, id);
    }
    if (!cartridge) throw new Error('Картридж не знайдено.');
    const plan = planScan_(cartridge, request);
    if (plan.response) return plan.response;
    const stageKey = plan.stageKey;
    const stage = plan.stage;
    const currentStatus = plan.currentStatus;
    const workPrice = plan.workPrice;

    const latest = latestJournalForId_(id);
    if (latest) {
      const eventTime = toDate_(latest.row[0]);
      if (eventTime && Date.now() - eventTime.getTime() < DEDUP_SECONDS * 1000) {
        return {
          ok: true, duplicate: true, name: String(cartridge.row[1] || ''),
          department: String(cartridge.row[2] || ''), comment: String(cartridge.row[6] || '')
        };
      }
    }

    ensureHeaderCached_(refillSheet, REFILL_HEADERS);
    const now = new Date();
    if (stageKey === 'B') {
      const cycleId = 'CYCLE-' + Utilities.getUuid();
      perfTime_('appendRow «Заправки» (новий цикл)', function() {
        refillSheet.appendRow([cycleId, id, cartridge.row[1], cartridge.row[2], '', now, String(request.workType).trim(), workPrice, '', '', userName, '']);
      });
    } else {
      const cycle = findLatestCycle_(refillSheet, id);
      if (!cycle) throw new Error('Не знайдено відкритий цикл картриджа.');
      perfTime_('setValue дати в «Заправки»', function() {
        if (stageKey === 'C') refillSheet.getRange(cycle.rowNumber, 9).setValue(now);
        else refillSheet.getRange(cycle.rowNumber, 10).setValue(now);
      });
    }

    perfTime_('setValues статусу в «Картриджі»', function() {
      cartridgeSheet.getRange(cartridge.rowNumber, 5, 1, 2).setValues([[stage.after, now]]);
    });
    // appendJournal_ сам скидає кеш списку/лічильників (одна інвалідація на скан).
    appendJournal_({
      at: now, id: id, action: stage.action, before: currentStatus, after: stage.after,
      user: userName, comment: '', source: 'скан'
    });
    invalidateStatsCache_();
    return {
      ok: true, id: id, statusBefore: currentStatus, statusAfter: stage.after,
      stage: stageKey, stageName: stage.action, nextStage: stage.next, user: userName,
      name: String(cartridge.row[1] || ''), department: String(cartridge.row[2] || ''), comment: String(cartridge.row[6] || '')
    };
  });
  // Лічильники лише читають — рахуємо після звільнення лока.
  if (result && !result.needWorkType && !result.duplicate) result.counts = getCountsValues_();
  return result;
}

function undoLast_(request, userName) {
  const result = withScriptLock_(function() {
    const id = normalizeId_(request.id);
    if (!id) throw new Error('ID обов’язковий.');
    const cartridgeSheet = getSheet_(SHEETS.cartridges);
    const cartridge = findCartridge_(cartridgeSheet, id);
    if (!cartridge) throw new Error('Картридж не знайдено.');
    const latest = latestJournalForId_(id);
    if (!latest || latest.row[7] !== 'скан') throw new Error('Скасувати можна лише останню дію сканування, якщо її ще не скасовано.');
    const stageKey = Object.keys(SCAN_STAGES).filter(function(key) { return SCAN_STAGES[key].action === displayActionName_(latest.row[2]); })[0];
    if (!stageKey || String(cartridge.row[4]) !== String(latest.row[4])) throw new Error('Останню дію сканування вже змінено; скасування неможливе.');
    const refillSheet = getSheet_(SHEETS.refills);
    const cycle = findLatestCycle_(refillSheet, id);
    if (!cycle) throw new Error('Не знайдено цикл для скасування.');
    const now = new Date();
    if (stageKey === 'B') {
      const previousComment = String(cycle.row[11] || '');
      const marker = 'Скасовано видачу на заправку ' + now.toISOString() + ' користувачем ' + userName;
      refillSheet.getRange(cycle.rowNumber, 12).setValue(previousComment ? previousComment + '\n' + marker : marker);
      refillSheet.getRange(cycle.rowNumber, 6, 1, 3).clearContent();
    } else if (stageKey === 'C') {
      refillSheet.getRange(cycle.rowNumber, 9).clearContent();
    } else {
      refillSheet.getRange(cycle.rowNumber, 10).clearContent();
    }
    const previousStatus = normalizedStatus_(latest.row[3]);
    const currentStatus = String(cartridge.row[4] || '');
    cartridgeSheet.getRange(cartridge.rowNumber, 5, 1, 2).setValues([[previousStatus, now]]);
    appendJournal_({
      at: now, id: id, action: 'Скасування',
      before: currentStatus, after: previousStatus, user: userName,
      comment: 'Скасовано останню дію сканування.', source: 'скасування'
    });
    invalidateStatsCache_();
    return { id: id, statusBefore: currentStatus, statusAfter: previousStatus, undoneStage: stageKey, user: userName };
  });
  // Картка й лічильники лише читаються — після звільнення лока.
  return Object.assign(getCartridge_({ id: result.id }), {
    statusBefore: result.statusBefore, statusAfter: result.statusAfter, undoneStage: result.undoneStage, user: result.user,
    counts: getCountsValues_()
  });
}

function normalizedStatus_(value) {
  return String(value || '').trim() === 'зареєстровано' ? 'на складі' : String(value || '').trim();
}

function requestedIds_(request) {
  if (!Array.isArray(request.ids) || request.ids.length < 1) throw new Error('Передайте хоча б один ID.');
  if (request.ids.length > 100) throw new Error('За один раз можна обробити не більше 100 ID.');
  return request.ids.map(function(id) { return String(id || '').trim(); });
}

function issueMany_(request, userName) {
  const result = withScriptLock_(function() {
    const ids = requestedIds_(request).map(normalizeId_);
    const note = String(request.note || '').trim();
    const cartridgeSheet = getSheet_(SHEETS.cartridges);
    const refillSheet = getSheet_(SHEETS.refills);
    const journalSheet = getSheet_(SHEETS.journal);
    ensureHeader_(cartridgeSheet, HEADERS.cartridges);
    ensureHeader_(refillSheet, REFILL_HEADERS);
    ensureHeader_(journalSheet, JOURNAL_HEADERS);
    const cartridgeRows = bodyValues_(cartridgeSheet, HEADERS.cartridges.length);
    const refillRows = bodyValues_(refillSheet, REFILL_HEADERS.length);
    const cartridgeIndex = {};
    const cycleIndex = {};
    cartridgeRows.forEach(function(row, index) {
      const id = normalizeId_(row[0]);
      if (id && cartridgeIndex[id] === undefined) cartridgeIndex[id] = index;
    });
    refillRows.forEach(function(row, index) {
      const id = normalizeId_(row[1]);
      if (id) cycleIndex[id] = index;
    });

    const now = new Date();
    const results = [];
    const journalRows = [];
    const processed = {};
    let changed = false;
    ids.forEach(function(id) {
      if (!id) { results.push({ id: id, ok: false, error: 'Порожній ID.' }); return; }
      if (processed[id]) { results.push({ id: id, ok: false, error: 'ID повторюється у списку.' }); return; }
      processed[id] = true;
      const index = cartridgeIndex[id];
      if (index === undefined) { results.push({ id: id, ok: false, error: 'Картридж не знайдено.' }); return; }
      const row = cartridgeRows[index];
      if (normalizedStatus_(row[4]) !== 'заправлений на складі') {
        results.push({ id: id, ok: false, error: 'Поточний статус: ' + normalizedStatus_(row[4]) + '.' });
        return;
      }
      const refillIndex = cycleIndex[id];
      if (refillIndex === undefined || !refillRows[refillIndex][5]) {
        results.push({ id: id, ok: false, error: 'Не знайдено цикл, готовий до видачі.' });
        return;
      }
      row[4] = 'виданий';
      row[5] = now;
      refillRows[refillIndex][9] = now;
      journalRows.push([now, id, 'Масова видача', 'заправлений на складі', 'виданий', userName, note, 'масова видача']);
      results.push({ id: id, ok: true });
      changed = true;
    });
    if (changed) {
      if (cartridgeRows.length) cartridgeSheet.getRange(2, 1, cartridgeRows.length, HEADERS.cartridges.length).setValues(cartridgeRows);
      if (refillRows.length) refillSheet.getRange(2, 1, refillRows.length, REFILL_HEADERS.length).setValues(refillRows);
      journalSheet.getRange(journalSheet.getLastRow() + 1, 1, journalRows.length, JOURNAL_HEADERS.length).setValues(journalRows);
      invalidateCartridgeListCache_();
    }
    return { ok: true, results: results };
  });
  result.counts = getCountsValues_(); // лише читання — після звільнення лока
  return result;
}

function undoMany_(request, userName) {
  const result = withScriptLock_(function() {
    const ids = requestedIds_(request).map(normalizeId_);
    const cartridgeSheet = getSheet_(SHEETS.cartridges);
    const refillSheet = getSheet_(SHEETS.refills);
    const journalSheet = getSheet_(SHEETS.journal);
    ensureHeader_(cartridgeSheet, HEADERS.cartridges);
    ensureHeader_(refillSheet, REFILL_HEADERS);
    ensureHeader_(journalSheet, JOURNAL_HEADERS);
    const cartridgeRows = bodyValues_(cartridgeSheet, HEADERS.cartridges.length);
    const refillRows = bodyValues_(refillSheet, REFILL_HEADERS.length);
    const journalBody = bodyValues_(journalSheet, JOURNAL_HEADERS.length);
    const cartridgeIndex = {};
    const cycleIndex = {};
    const latestJournalIndex = {};
    cartridgeRows.forEach(function(row, index) { const id = normalizeId_(row[0]); if (id && cartridgeIndex[id] === undefined) cartridgeIndex[id] = index; });
    refillRows.forEach(function(row, index) { const id = normalizeId_(row[1]); if (id) cycleIndex[id] = index; });
    journalBody.forEach(function(row, index) { const id = normalizeId_(row[1]); if (id) latestJournalIndex[id] = index; });

    const now = new Date();
    const results = [];
    const journalRows = [];
    const processed = {};
    let changed = false;
    ids.forEach(function(id) {
      if (!id) { results.push({ id: id, ok: false, error: 'Порожній ID.' }); return; }
      if (processed[id]) { results.push({ id: id, ok: false, error: 'ID повторюється у списку.' }); return; }
      processed[id] = true;
      const ci = cartridgeIndex[id], ji = latestJournalIndex[id], ri = cycleIndex[id];
      if (ci === undefined || ji === undefined || ri === undefined) { results.push({ id: id, ok: false, error: 'Не знайдено останню видачу.' }); return; }
      const cartridge = cartridgeRows[ci];
      const event = journalBody[ji];
      const eventAction = displayActionName_(event[2]);
      if (normalizedStatus_(cartridge[4]) !== 'виданий' || ['Видача', 'Масова видача'].indexOf(eventAction) === -1 || ['скан', 'масова видача'].indexOf(String(event[7])) === -1) {
        results.push({ id: id, ok: false, error: 'Остання дія не є видачею.' });
        return;
      }
      cartridge[4] = normalizedStatus_(event[3]) || 'заправлений на складі';
      cartridge[5] = now;
      refillRows[ri][9] = '';
      journalRows.push([now, id, 'Скасування', 'виданий', cartridge[4], userName, 'Скасовано останню видачу.', 'скасування']);
      results.push({ id: id, ok: true });
      changed = true;
    });
    if (changed) {
      if (cartridgeRows.length) cartridgeSheet.getRange(2, 1, cartridgeRows.length, HEADERS.cartridges.length).setValues(cartridgeRows);
      if (refillRows.length) refillSheet.getRange(2, 1, refillRows.length, REFILL_HEADERS.length).setValues(refillRows);
      journalSheet.getRange(journalSheet.getLastRow() + 1, 1, journalRows.length, JOURNAL_HEADERS.length).setValues(journalRows);
      invalidateCartridgeListCache_();
    }
    return { ok: true, results: results };
  });
  result.counts = getCountsValues_(); // лише читання — після звільнення лока
  return result;
}

function editCartridge_(request, userName) {
  const result = withScriptLock_(function() {
    const id = normalizeId_(request.id);
    const reason = String(request.reason || '').trim();
    if (!id) throw new Error('ID обов’язковий.');
    if (!reason) throw new Error('Причина ручної правки обов’язкова.');
    const hasStatus = Object.prototype.hasOwnProperty.call(request, 'status');
    const hasComment = Object.prototype.hasOwnProperty.call(request, 'comment');
    const hasWorkType = Object.prototype.hasOwnProperty.call(request, 'workType');
    if (!hasStatus && !hasComment && !hasWorkType) throw new Error('Не передано жодного поля для зміни.');
    const cartridgeSheet = getSheet_(SHEETS.cartridges);
    const cartridge = findCartridge_(cartridgeSheet, id);
    if (!cartridge) throw new Error('Картридж не знайдено.');
    const before = { status: normalizedStatus_(cartridge.row[4]), comment: cartridge.row[6] || '', workType: '', price: '' };
    const after = { status: before.status, comment: before.comment, workType: '', price: '' };
    if (hasStatus) {
      after.status = String(request.status).trim();
      if (CARTRIDGE_STATUSES.indexOf(after.status) === -1) throw new Error('Невідомий статус картриджа.');
    }
    if (hasComment) after.comment = String(request.comment === null ? '' : request.comment);

    let cycle = null;
    let refillSheet = null;
    if (hasWorkType) {
      after.workType = String(request.workType).trim();
      if (WORK_TYPES.indexOf(after.workType) === -1) throw new Error('Невідомий тип роботи.');
      refillSheet = getSheet_(SHEETS.refills);
      cycle = findLatestCycle_(refillSheet, id);
      if (!cycle) throw new Error('Для зміни типу роботи не знайдено циклу заправки.');
      before.workType = cycle.row[6] || '';
      before.price = cycle.row[7] || '';
      after.price = priceForWorkType_(String(cartridge.row[1]).trim(), after.workType);
    }

    const now = new Date();
    cartridgeSheet.getRange(cartridge.rowNumber, 5, 1, 3).setValues([[after.status, now, after.comment]]);
    if (hasWorkType) {
      refillSheet.getRange(cycle.rowNumber, 7, 1, 2).setValues([[after.workType, after.price]]);
      invalidateStatsCache_();
    }
    appendJournal_({
      at: now, id: id, action: 'Ручна правка', before: before.status, after: after.status,
      user: userName, comment: JSON.stringify({ reason: reason, before: before, after: after }), source: 'ручна правка'
    });
    // Кеш списку й лічильників уже скинув appendJournal_.
    return { id: id, statusBefore: before.status, statusAfter: after.status, user: userName };
  });
  return Object.assign(getCartridge_({ id: result.id }), {
    statusBefore: result.statusBefore, statusAfter: result.statusAfter, user: result.user,
    counts: getCountsValues_()
  });
}

function updateComment_(request, userName) {
  const written = withScriptLock_(function() {
    const id = normalizeId_(request.id);
    const comment = String(request.comment === null || request.comment === undefined ? '' : request.comment).trim();
    if (!id) throw new Error('ID обов’язковий.');
    if (comment.length > 100) throw new Error('Коментар має містити не більше 100 символів.');
    const sheet = getSheet_(SHEETS.cartridges);
    ensureHeader_(sheet, HEADERS.cartridges);
    const found = findCartridge_(sheet, id);
    if (!found) throw new Error('Картридж ' + id + ' не знайдено.');
    const oldComment = String(found.row[6] || '');
    const status = normalizedStatus_(found.row[4]);
    const updatedAt = new Date();
    sheet.getRange(found.rowNumber, 6, 1, 2).setValues([[updatedAt, comment]]);
    appendJournal_({
      at: updatedAt, id: id, action: 'Зміна коментаря', before: status, after: status,
      user: userName, comment: 'було: ' + oldComment + ' -> стало: ' + comment, source: 'ручна правка'
    });
    // Кеш списку й лічильників уже скинув appendJournal_.
    return { id: id, updatedAt: updatedAt };
  });
  const result = getCartridge_({ id: written.id });
  result.updatedAt = written.updatedAt;
  result.cartridge.updatedAt = written.updatedAt;
  return Object.assign(result, { ok: true });
}

function migrateJournalActionNames() {
  return withScriptLock_(function() {
    const sheet = getSheet_(SHEETS.journal);
    ensureHeader_(sheet, JOURNAL_HEADERS);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) { Logger.log('У Журналі немає записів.'); return { migrated: 0 }; }
    const range = sheet.getRange(2, 3, lastRow - 1, 1);
    const values = range.getValues();
    const unique = Array.from(new Set(values.map(function(row) { return String(row[0] || '').trim(); })));
    Logger.log('Унікальні значення «Дія»: ' + JSON.stringify(unique));
    let migrated = 0;
    const next = values.map(function(row) {
      const oldValue = String(row[0] || '');
      const canonical = displayActionName_(oldValue);
      const known = ['Відправка на заправку', 'Прийом із заправки', 'Видача', 'Скасування', 'Ручна правка', 'Зміна коментаря', 'Масова видача', 'Довідник', 'Користувач'];
      if (known.indexOf(canonical) !== -1 && canonical !== oldValue) { migrated++; return [canonical]; }
      if (oldValue && known.indexOf(canonical) === -1) Logger.log('Невідоме значення «Дія», залишено без змін: ' + oldValue);
      return [oldValue];
    });
    if (migrated) range.setValues(next);
    return { migrated: migrated, uniqueValues: unique };
  });
}

function migrateIdsToDigits() {
  return withScriptLock_(function() {
    const specs = [
      { sheet: getSheet_(SHEETS.cartridges), column: 1, header: HEADERS.cartridges },
      { sheet: getSheet_(SHEETS.refills), column: 2, header: REFILL_HEADERS },
      { sheet: getSheet_(SHEETS.journal), column: 2, header: JOURNAL_HEADERS }
    ];
    const plans = specs.map(function(spec) {
      ensureHeader_(spec.sheet, spec.header);
      const lastRow = spec.sheet.getLastRow();
      const range = lastRow < 2 ? null : spec.sheet.getRange(2, spec.column, lastRow - 1, 1);
      const values = range ? range.getValues() : [];
      let count = 0;
      values.forEach(function(row) { if (/^CRT-\d{6,}$/i.test(String(row[0] || '').trim())) count++; });
      Logger.log(spec.sheet.getName() + ': ID для зміни — ' + count);
      return { sheet: spec.sheet, column: spec.column, range: range, values: values, count: count };
    });
    const counts = {};
    plans.forEach(function(plan) {
      counts[plan.sheet.getName()] = plan.count;
      if (!plan.range || !plan.count) return;
      plan.sheet.getRange(1, plan.column, plan.sheet.getMaxRows(), 1).setNumberFormat('@');
      plan.range.setValues(plan.values.map(function(row) {
        const raw = String(row[0] || '').trim();
        return [/^CRT-\d{6,}$/i.test(raw) ? normalizeId_(raw) : row[0]];
      }));
    });
    invalidateDirectoryCaches_();
    return { changed: counts };
  });
}

function resetIdCounter(startFrom) {
  return withScriptLock_(function() {
    const sheet = getSheet_(SHEETS.cartridges);
    if (sheet.getLastRow() > 1) throw new Error('Лічильник можна скинути лише коли аркуш «Картриджі» не має рядків даних.');
    const next = startFrom === undefined || startFrom === null || startFrom === '' ? 1 : Number(startFrom);
    if (!Number.isSafeInteger(next) || next < 1) throw new Error('startFrom має бути додатним цілим числом.');
    PropertiesService.getScriptProperties().setProperty('CARTRIDGE_COUNTER', String(next - 1));
    return { nextId: normalizeId_(String(next)) };
  });
}

function getRefills_(request) {
  return withScriptLock_(function() {
    const from = request.from ? parseDateBoundary_(request.from, false) : null;
    const to = request.to ? parseDateBoundary_(request.to, true) : null;
    if (request.from && !from) throw new Error('Некоректна дата from.');
    if (request.to && !to) throw new Error('Некоректна дата to.');
    if (from && to && from > to) throw new Error('Дата from має передувати даті to.');
    const sheet = getSheet_(SHEETS.refills);
    const rows = bodyValues_(sheet, REFILL_HEADERS.length);
    const result = rows.filter(function(row) {
      if (!row[0]) return false;
      const date = toDate_(row[5]) || toDate_(row[4]);
      if (!date) return false;
      return (!from || date >= from) && (!to || date <= to);
    }).map(function(row) {
      const item = {};
      REFILL_HEADERS.forEach(function(header, index) { item[header] = header === 'ID' ? normalizeId_(row[index]) : row[index]; });
      return item;
    });
    return { ok: true, refills: result };
  });
}

function getStats_(request) {
  const fromText = String(request.from || '').trim();
  const toText = String(request.to || '').trim();
  const from = parseDateBoundary_(fromText, false);
  const to = parseDateBoundary_(toText, true);
  if (!from) throw new Error('Вкажіть коректну дату початку періоду.');
  if (!to) throw new Error('Вкажіть коректну дату завершення періоду.');
  if (from > to) throw new Error('Дата початку має передувати даті завершення.');

  const properties = PropertiesService.getScriptProperties();
  const revision = properties.getProperty(STATS_CACHE_VERSION_PROPERTY) || '0';
  const cacheKey = 'app_stats_v1_' + revision + '_' + fromText + '_' + toText;
  const cache = CacheService.getScriptCache();
  const cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); }
    catch (_) { cache.remove(cacheKey); }
  }

  const sheet = getSheet_(SHEETS.refills);
  const lastRow = sheet.getLastRow();
  if (lastRow > 0) {
    const actual = sheet.getRange(1, 1, 1, REFILL_HEADERS.length).getValues()[0];
    if (REFILL_HEADERS.some(function(header, index) { return String(actual[index] || '').trim() !== header; })) {
      throw new Error('Неправильні заголовки аркуша «Заправки».');
    }
  }
  const rows = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, REFILL_HEADERS.length).getValues();
  const byName = Object.create(null);
  const byDepartment = Object.create(null);
  const byWorkType = Object.create(null);
  const byId = Object.create(null);
  const byMonth = Object.create(null);
  let count = 0;
  let amount = 0;
  let completedDays = 0;
  let completedCount = 0;

  rows.forEach(function(row) {
    const sentAt = toDate_(row[5]);
    if (!sentAt || sentAt < from || sentAt > to) return;
    if (String(row[11] || '').indexOf('Скасовано видачу на заправку') !== -1) return;

    const name = String(row[2] || 'Не вказано');
    const department = String(row[3] || 'Не вказано');
    const workType = String(row[6] || 'Не вказано');
    const id = normalizeId_(row[1]);
    const priceValue = row[7] === '' || row[7] === null || row[7] === undefined ? 0 : Number(row[7]);
    const price = Number.isFinite(priceValue) ? priceValue : 0;
    const month = Utilities.formatDate(sentAt, Session.getScriptTimeZone(), 'yyyy-MM');

    count++;
    amount += price;
    statsGroup_(byName, name, 'name').add(price);
    statsGroup_(byDepartment, department, 'department').add(price);
    statsGroup_(byWorkType, workType, 'workType').add(price);
    statsGroup_(byId, id, 'id', name, department).add(price);
    if (!byMonth[month]) byMonth[month] = { month: month, count: 0, amount: 0 };
    byMonth[month].count++;
    byMonth[month].amount += price;

    const returnedAt = toDate_(row[8]);
    if (returnedAt && returnedAt >= sentAt) {
      completedDays += (returnedAt.getTime() - sentAt.getTime()) / 86400000;
      completedCount++;
    }
  });

  const result = {
    ok: true,
    from: fromText,
    to: toText,
    summary: {
      count: count,
      amount: amount,
      averagePrice: count ? amount / count : 0,
      averageDays: completedCount ? completedDays / completedCount : 0,
      completedCycles: completedCount
    },
    byName: statsGroupsArray_(byName, 'name'),
    byDepartment: statsGroupsArray_(byDepartment, 'department'),
    byWorkType: statsGroupsArray_(byWorkType, 'workType'),
    topCartridges: statsGroupsArray_(byId, 'id').slice(0, 10),
    byMonth: statsMonths_(from, to, byMonth)
  };
  try { cache.put(cacheKey, JSON.stringify(result), STATS_CACHE_SECONDS); }
  catch (_) { /* Великі звіти повертаються без кешування. */ }
  return result;
}

function statsGroup_(collection, key, field, name, department) {
  if (!collection[key]) {
    collection[key] = { count: 0, amount: 0 };
    collection[key][field] = key;
    if (field === 'id') { collection[key].name = name; collection[key].department = department; }
  }
  return {
    add: function(price) {
      collection[key].count++;
      collection[key].amount += price;
    }
  };
}

function statsGroupsArray_(collection, field) {
  return Object.keys(collection).map(function(key) {
    const item = collection[key];
    if (field === 'name') item.averagePrice = item.count ? item.amount / item.count : 0;
    return item;
  }).sort(function(a, b) {
    return b.count - a.count || b.amount - a.amount || String(a[field]).localeCompare(String(b[field]), 'uk');
  });
}

function statsMonths_(from, to, groupedMonths) {
  const result = [];
  const month = new Date(from.getFullYear(), from.getMonth(), 1);
  const lastMonth = new Date(to.getFullYear(), to.getMonth(), 1);
  while (month <= lastMonth) {
    const key = Utilities.formatDate(month, Session.getScriptTimeZone(), 'yyyy-MM');
    result.push(groupedMonths[key] || { month: key, count: 0, amount: 0 });
    month.setMonth(month.getMonth() + 1);
  }
  return result;
}

function invalidateStatsCache_() {
  const properties = PropertiesService.getScriptProperties();
  const current = Number(properties.getProperty(STATS_CACHE_VERSION_PROPERTY) || 0);
  properties.setProperty(STATS_CACHE_VERSION_PROPERTY, String((Number.isSafeInteger(current) && current >= 0 ? current : 0) + 1));
}

function testStatsBackendStage7() {
  const marker = '__TEST_STATS_' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  const name = marker + '_name';
  const department = marker + '_department';
  const id = '9876543210123';
  const date = function(value) { return Utilities.parseDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); };
  const rows = [
    [marker + '_1', id, name, department, date('2001-02-09 09:00:00'), date('2001-02-10 10:00:00'), 'Заправка', 100, date('2001-02-12 10:00:00'), '', 'Тест', marker],
    [marker + '_2', id, name, department, date('2001-02-14 09:00:00'), date('2001-02-15 10:00:00'), 'Обслуговування', 200, '', '', 'Тест', marker],
    [marker + '_3', id, name, department, date('2001-02-17 09:00:00'), date('2001-02-18 10:00:00'), 'Заправка', 999, '', '', 'Тест', 'Скасовано видачу на заправку ' + marker],
    [marker + '_4', id, name, department, date('2001-03-01 09:00:00'), date('2001-03-02 10:00:00'), 'Заправка', 777, '', '', 'Тест', marker]
  ];
  try {
    withScriptLock_(function() {
      const sheet = getSheet_(SHEETS.refills);
      ensureHeader_(sheet, REFILL_HEADERS);
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, REFILL_HEADERS.length).setValues(rows);
      invalidateStatsCache_();
    });
    const result = getStats_({ from: '2001-02-01', to: '2001-02-28' });
    assertEqual_(result.summary.count, 2, 'Кількість заправок у тесті');
    assertEqual_(result.summary.amount, 300, 'Сума заправок у тесті');
    assertEqual_(result.summary.averagePrice, 150, 'Середня ціна у тесті');
    if (Math.abs(result.summary.averageDays - 2) > 0.000001) throw new Error('Середній час у тесті має дорівнювати 2 дням.');
    assertEqual_(result.byName[0].count, 2, 'Кількість за найменуванням');
    assertEqual_(result.byName[0].amount, 300, 'Сума за найменуванням');
    assertEqual_(result.byDepartment[0].count, 2, 'Кількість за відділенням');
    assertEqual_(result.byWorkType.length, 2, 'Кількість типів роботи');
    assertEqual_(result.topCartridges[0].count, 2, 'Кількість у ТОП ID');
    assertEqual_(result.byMonth.length, 1, 'Кількість місяців');
    assertEqual_(result.byMonth[0].count, 2, 'Кількість у місячному ряді');
    assertEqual_(result.byMonth[0].amount, 300, 'Сума у місячному ряді');
    Logger.log('OK: getStats рахує тестові цикли, відкидає скасований та цикл поза періодом.');
  } finally {
    withScriptLock_(function() {
      const sheet = getSheet_(SHEETS.refills);
      const data = bodyValues_(sheet, REFILL_HEADERS.length);
      for (let i = data.length - 1; i >= 0; i--) {
        if (String(data[i][0] || '').indexOf(marker) === 0) sheet.deleteRow(i + 2);
      }
      invalidateStatsCache_();
    });
  }
}

// Кеш «ID → номер рядка» у CacheService: при влучанні — одне читання рядка замість
// getLastRow + читання всієї колонки ID + читання рядка. Рядок перевіряється за ID,
// тож застарілий запис (ручне сортування/видалення в аркуші) просто веде до повного пошуку.
const CARTRIDGE_ROW_CACHE_PREFIX = 'cartridge_row_';
const CARTRIDGE_ROW_CACHE_SECONDS = 21600;

function rememberCartridgeRows_(rowsById) {
  const values = {};
  Object.keys(rowsById).forEach(function(id) { values[CARTRIDGE_ROW_CACHE_PREFIX + id] = String(rowsById[id]); });
  try { CacheService.getScriptCache().putAll(values, CARTRIDGE_ROW_CACHE_SECONDS); } catch (_) { /* Cache is optional. */ }
}

function findCartridge_(sheet, id) {
  const target = normalizeId_(id);
  const cache = CacheService.getScriptCache();
  const cacheKey = CARTRIDGE_ROW_CACHE_PREFIX + target;
  const cachedRow = Number(target ? cache.get(cacheKey) : 0);
  if (Number.isInteger(cachedRow) && cachedRow >= 2) {
    try {
      const row = perfTime_('читання рядка картриджа за кешованим номером', function() {
        return sheet.getRange(cachedRow, 1, 1, HEADERS.cartridges.length).getValues()[0];
      });
      if (normalizeId_(row[0]) === target) return { rowNumber: cachedRow, row: row };
    } catch (_) { /* Row is outside the sheet now: fall back to the full search. */ }
    cache.remove(cacheKey);
  }
  perfNote_('кеш рядка картриджа: MISS → повний пошук');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let offset = -1;
  for (let i = 0; i < ids.length; i++) if (normalizeId_(ids[i][0]) === target) { offset = i; break; }
  if (offset < 0) return null;
  const rowNumber = offset + 2;
  const result = { rowNumber: rowNumber, row: sheet.getRange(rowNumber, 1, 1, HEADERS.cartridges.length).getValues()[0] };
  if (target) rememberCartridgeRows_({ [target]: rowNumber });
  return result;
}

function latestJournalForId_(id) {
  const sheet = getSheet_(SHEETS.journal);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  let rowNumber = 0;
  for (let i = ids.length - 1; i >= 0; i--) if (normalizeId_(ids[i][0]) === normalizeId_(id)) { rowNumber = i + 2; break; }
  if (!rowNumber) return null;
  return { rowNumber: rowNumber, row: sheet.getRange(rowNumber, 1, 1, JOURNAL_HEADERS.length).getValues()[0] };
}

function appendJournal_(event) {
  const sheet = getSheet_(SHEETS.journal);
  ensureHeaderCached_(sheet, JOURNAL_HEADERS);
  const id = event.id === '—' ? '—' : normalizeId_(event.id);
  perfTime_('appendRow «Журнал»', function() {
    sheet.appendRow([event.at, id, event.action, event.before, event.after, event.user, event.comment, event.source]);
  });
  invalidateCartridgeListCache_();
}

function findLatestCycle_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  let rowNumber = 0;
  for (let i = ids.length - 1; i >= 0; i--) if (normalizeId_(ids[i][0]) === normalizeId_(id)) { rowNumber = i + 2; break; }
  if (!rowNumber) return null;
  return { rowNumber: rowNumber, row: sheet.getRange(rowNumber, 1, 1, REFILL_HEADERS.length).getValues()[0] };
}

function pricesForName_(name) {
  // Archived entries stay available for existing cartridges and historical cycles.
  const item = getDirectoryLists_().prices.filter(function(row) { return row.name === name; })[0];
  if (!item) throw new Error('Найменування відсутнє у довіднику цін.');
  return { 'Заправка': item.refill, 'Обслуговування': item.service, 'Заправка+Обслуговування': item.refillAndService };
}

function priceForWorkType_(name, workType) {
  const prices = pricesForName_(name);
  const price = prices[workType];
  if (price === '' || price === null || price === undefined) throw new Error('У прайсі не вказано ціну для цього типу роботи.');
  return price;
}

function toDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  if (value === '' || value === null || value === undefined) return null;
  const date = new Date(value);
  return isNaN(date.getTime()) ? null : date;
}

function parseDateBoundary_(value, endOfDay) {
  const text = String(value).trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) return null;
  const timeZone = Session.getScriptTimeZone();
  const date = Utilities.parseDate(text + (endOfDay ? ' 23:59:59' : ' 00:00:00'), timeZone, 'yyyy-MM-dd HH:mm:ss');
  if (!date || isNaN(date.getTime()) || Utilities.formatDate(date, timeZone, 'yyyy-MM-dd') !== text) return null;
  if (endOfDay) date.setMilliseconds(999);
  return date;
}

function testLifecycleBackendStage2() {
  const testIds = [];
  try {
    const lists = getLists_();
    if (!lists.prices.length || !lists.departments.length) throw new Error('Для тесту потрібні прайс і відділ у довідниках.');
    const priceFieldByWorkType = {
      'Заправка': 'refill',
      'Обслуговування': 'service',
      'Заправка+Обслуговування': 'refillAndService'
    };
    const usablePrice = lists.prices.map(function(item) {
      const workType = WORK_TYPES.filter(function(type) {
        const value = item[priceFieldByWorkType[type]];
        return value !== '' && value !== null && value !== undefined;
      })[0];
      return workType ? { item: item, workType: workType } : null;
    }).filter(Boolean)[0];
    if (!usablePrice) {
      const rawPriceRows = values_(getSheet_(SHEETS.prices));
      const diagnostics = JSON.stringify({ headers: rawPriceRows[0] || [], rows: rawPriceRows.slice(1) });
      throw new Error('Для тесту потрібна хоча б одна заповнена ціна в довіднику. Прочитано: ' + diagnostics);
    }
    const name = usablePrice.item.name;
    const workType = usablePrice.workType;
    const department = lists.departments[0];
    const actor = '__TEST_SESSION_USER__';
    const fullCycleId = createTestCartridge_(name, department, testIds);

    assertEqual_(getCartridge_({ id: fullCycleId }).cartridge.status, 'на складі', 'Початковий статус');
    const needType = scan_({ id: fullCycleId, expectStage: 'Б' }, actor);
    if (needType.needWorkType !== true || !needType.prices) throw new Error('Етап Б без типу роботи не повернув список цін.');
    assertThrows_(function() { scan_({ id: fullCycleId, workType: '__UNKNOWN_WORK_TYPE__' }, actor); }, 'невідомий тип');
    const stepB = scan_({ id: fullCycleId, workType: workType, expectStage: 'Б' }, actor);
    assertEqual_(stepB.stage, 'B', 'Етап Б');
    const duplicate = scan_({ id: fullCycleId }, actor);
    if (duplicate.duplicate !== true) throw new Error('Повторний скан у межах DEDUP_SECONDS не повернув duplicate.');
    ageLatestTestJournal_(fullCycleId);
    assertEqual_(scan_({ id: fullCycleId, expectStage: 'В' }, actor).stage, 'C', 'Етап В');
    ageLatestTestJournal_(fullCycleId);
    assertEqual_(scan_({ id: fullCycleId, expectStage: 'Г' }, actor).stage, 'D', 'Етап Г');
    assertEqual_(getCartridge_({ id: fullCycleId }).cartridge.status, 'виданий', 'Статус після повного циклу');

    testUndoStage_(name, department, workType, actor, testIds, 'B');
    testUndoStage_(name, department, workType, actor, testIds, 'C');
    testUndoStage_(name, department, workType, actor, testIds, 'D');
    const wrongStageId = createTestCartridge_(name, department, testIds);
    try { scan_({ id: wrongStageId, expectStage: 'Г' }, actor); throw new Error('Не відхилено неправильний expectStage.'); }
    catch (error) { if (error.code !== 'wrongStage') throw error; }
    assertEqual_(getCartridge_({ id: wrongStageId }).cartridge.status, 'на складі', 'Статус після відхиленого етапу');
    assertThrows_(function() { scan_({ id: '__UNKNOWN_TEST_CARTRIDGE__' }, actor); }, 'не знайдено');
    assertThrows_(function() { editCartridge_({ id: fullCycleId, comment: 'test' }, actor); }, 'причина');
    Logger.log('OK: повний цикл Б-В-Г, антидубль, три скасування та expectStage.');
  } finally {
    cleanupTestCartridges_(testIds);
  }
}

function createTestCartridge_(name, department, testIds) {
  const result = registerCartridges_({ name: name, department: department, qty: 1 });
  testIds.push(result.ids[0]);
  return result.ids[0];
}

function testIssueManyAndUndoStage6() {
  const marker = '__TEST_MASS_ISSUE__' + Utilities.getUuid().slice(0, 8);
  const start = withScriptLock_(function() {
    const properties = PropertiesService.getScriptProperties();
    let current = Number(properties.getProperty('CARTRIDGE_COUNTER') || 0);
    const existing = bodyValues_(getSheet_(SHEETS.cartridges), HEADERS.cartridges.length);
    existing.forEach(function(row) { const id = normalizeId_(row[0]); if (/^\d+$/.test(id)) current = Math.max(current, Number(id)); });
    properties.setProperty('CARTRIDGE_COUNTER', String(current + 3));
    return current + 1;
  });
  const ids = [0, 1, 2].map(function(offset) { return normalizeId_(String(start + offset)); });
  const actor = '__TEST_SESSION_USER__';
  const now = new Date();
  try {
    withScriptLock_(function() {
      const cartridges = getSheet_(SHEETS.cartridges);
      const refills = getSheet_(SHEETS.refills);
      ensureHeader_(cartridges, HEADERS.cartridges);
      ensureHeader_(refills, REFILL_HEADERS);
      const cartridgeRows = ids.map(function(id, index) {
        return [id, marker, '__TEST_DEPT__', now, index === 2 ? 'на складі' : 'заправлений на складі', now, marker];
      });
      const refillRows = ids.slice(0, 2).map(function(id, index) {
        return ['CYCLE-' + marker + '-' + index, id, marker, '__TEST_DEPT__', '', now, 'Заправка', 1, now, '', actor, marker];
      });
      cartridges.getRange(cartridges.getLastRow() + 1, 1, cartridgeRows.length, HEADERS.cartridges.length).setValues(cartridgeRows);
      refills.getRange(refills.getLastRow() + 1, 1, refillRows.length, REFILL_HEADERS.length).setValues(refillRows);
      invalidateCartridgeListCache_();
    });
    let rejected = false;
    try { scan_({ id: ids[2], expectStage: 'Г' }, actor); }
    catch (error) { rejected = error.code === 'wrongStage'; }
    if (!rejected) throw new Error('Скан із неправильним expectStage не був відхилений.');
    assertEqual_(getCartridge_({ id: ids[2] }).cartridge.status, 'на складі', 'Статус після неправильного етапу');
    const issued = issueMany_({ ids: ids, note: 'Тестова примітка' }, actor);
    if (!issued.results[0].ok || !issued.results[1].ok || issued.results[2].ok) throw new Error('Масова видача не відхилила картридж у неправильному статусі.');
    const undone = undoMany_({ ids: ids.slice(0, 2) }, actor);
    if (!undone.results[0].ok || !undone.results[1].ok) throw new Error('Не вдалося скасувати масову видачу.');
    ids.slice(0, 2).forEach(function(id) { assertEqual_(getCartridge_({ id: id }).cartridge.status, 'заправлений на складі', 'Статус після скасування видачі'); });
    Logger.log('OK: два успішні й один відхилений, неправильний expectStage без змін, скасування масової видачі.');
  } finally {
    cleanupTestCartridges_(ids);
  }
}

function testUndoStage_(name, department, workType, actor, testIds, wantedStage) {
  const id = createTestCartridge_(name, department, testIds);
  scan_({ id: id, expectStage: 'Б' }, actor);
  scan_({ id: id, workType: workType, expectStage: 'Б' }, actor);
  if (wantedStage === 'B') {
    assertEqual_(undoLast_({ id: id }, actor).undoneStage, 'B', 'Скасування етапу Б');
    return;
  }
  ageLatestTestJournal_(id);
  scan_({ id: id, expectStage: 'В' }, actor);
  if (wantedStage === 'C') {
    assertEqual_(undoLast_({ id: id }, actor).undoneStage, 'C', 'Скасування етапу В');
    return;
  }
  ageLatestTestJournal_(id);
  scan_({ id: id, expectStage: 'Г' }, actor);
  assertEqual_(undoLast_({ id: id }, actor).undoneStage, 'D', 'Скасування етапу Г');
}

function ageLatestTestJournal_(id) {
  withScriptLock_(function() {
    const latest = latestJournalForId_(id);
    if (!latest) throw new Error('Не знайдено журнальний рядок тестового картриджа.');
    getSheet_(SHEETS.journal).getRange(latest.rowNumber, 1).setValue(new Date(Date.now() - (DEDUP_SECONDS + 1) * 1000));
  });
}

function cleanupTestCartridges_(ids) {
  if (!ids.length) return;
  const idMap = {};
  ids.forEach(function(id) { idMap[normalizeId_(id)] = true; });
  withScriptLock_(function() {
    [SHEETS.journal, SHEETS.refills, SHEETS.cartridges].forEach(function(sheetName) {
      const sheet = getSheet_(sheetName);
      const rows = values_(sheet);
      const idColumn = sheetName === SHEETS.journal ? 1 : sheetName === SHEETS.refills ? 1 : 0;
      for (let i = rows.length - 1; i > 0; i--) {
        if (idMap[normalizeId_(rows[i][idColumn])]) sheet.deleteRow(i + 1);
      }
    });
    invalidateCartridgeListCache_();
  });
}

function assertEqual_(actual, expected, label) {
  if (actual !== expected) throw new Error(label + ': очікувалося «' + expected + '», отримано «' + actual + '».');
}

// Ручні перевірки для редактора Apps Script. Тести з префіксом test не запускаються автоматично.
function testLoginRejectsUnknownAndInactive() {
  const code = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE') || '';
  assertThrows_(function() { login_({ name: '__TEST_NONEXISTENT_USER__', accessCode: code }); }, "Неправильне ім'я або код доступу");
  const rows = getSheet_(SHEETS.users).getDataRange().getValues();
  const inactive = rows.slice(1).filter(function(row) { return String(row[0] || '').trim() && !activeValue_(row[1]); })[0];
  if (!inactive) throw new Error('Додайте неактивного тестового користувача в аркуш «Користувачі».');
  assertThrows_(function() { login_({ name: String(inactive[0]).trim(), accessCode: code }); }, "Неправильне ім'я або код доступу");
  Logger.log('OK: невідомого й неактивного користувача відхилено.');
}

function testRegistrationSequence() {
  const lists = getLists_();
  if (!lists.prices.length || !lists.departments.length) throw new Error('Для тесту потрібні найменування та відділ у довідниках.');
  const first = registerCartridges_({ name: lists.prices[0].name, department: lists.departments[0], qty: 1 });
  const second = registerCartridges_({ name: lists.prices[0].name, department: lists.departments[0], qty: 1 });
  if (first.ids[0] === second.ids[0]) throw new Error('Помилка: ID двох реєстрацій збігаються.');
  Logger.log('OK: створені різні ID: ' + first.ids[0] + ', ' + second.ids[0]);
}

function testDigitIdFormats() {
  [['CRT-000123', '000123'], ['123', '000123'], ['000123', '000123'], ['  000123 ', '000123'], ['https://example.test/scan.html?c=000123', '000123']].forEach(function(pair) {
    if (normalizeId_(pair[0]) !== pair[1]) throw new Error('Неправильна нормалізація ID: ' + pair[0]);
  });
  const lists = getLists_();
  if (!lists.prices.length || !lists.departments.length) throw new Error('Для тесту потрібні найменування та відділ у довідниках.');
  const testIds = [];
  try {
    const created = registerCartridges_({ name: lists.prices[0].name, department: lists.departments[0], qty: 1 });
    const id = created.ids[0];
    testIds.push(id);
    if (!new RegExp('^\\d{' + ID_WIDTH + ',}$').test(id)) throw new Error('ID має містити лише цифри потрібної довжини.');
    const stored = getSheet_(SHEETS.cartridges).getRange(findCartridge_(getSheet_(SHEETS.cartridges), id).rowNumber, 1).getValue();
    if (typeof stored !== 'string' || stored !== id) throw new Error('ID у таблиці має лишатися текстом із ведучими нулями.');
    const shortened = id.replace(/^0+(?=\d)/, '');
    const inputs = ['CRT-' + id, shortened, id, '  ' + id + ' ', 'https://example.test/scan.html?c=' + id];
    inputs.forEach(function(input) {
      if (normalizeId_(input) !== id) throw new Error('normalizeId_ не нормалізував: ' + input);
      if (getCartridge_({ id: input }).cartridge.id !== id) throw new Error('Не знайдено картку за форматом: ' + input);
    });
    Logger.log('OK: ID лише з цифр, ведучі нулі збережені, картка знаходиться за старим форматом, числом, пробілами й URL.');
  } finally {
    cleanupTestCartridges_(testIds);
  }
}

function testRegistrationValidationRejectsInvalidInput() {
  const lists = getLists_();
  if (!lists.departments.length || !lists.prices.length) throw new Error('Для тесту потрібні найменування та відділ у довідниках.');
  const department = lists.departments[0];
  const name = lists.prices[0].name;
  assertThrows_(function() { registerCartridges_({ name: '', department: department, qty: 1 }); }, 'обов’язкове');
  assertThrows_(function() { registerCartridges_({ name: name, department: '', qty: 1 }); }, 'обов’язковий');
  assertThrows_(function() { registerCartridges_({ name: '__UNKNOWN_TEST_NAME__', department: department, qty: 1 }); }, 'довіднику');
  Logger.log('OK: порожні поля й незнайоме найменування відхилено.');
}

function testProtectedActionRejectsMissingSession() {
  const response = routeRequest_({ action: 'getLists' });
  const body = JSON.parse(response.getContent());
  if (body.ok !== false || !body.error) throw new Error('Запит без сесії не був відхилений.');
  Logger.log('OK: запит без сесії відхилено: ' + body.error);
}

function assertThrows_(callback, messagePart) {
  try { callback(); } catch (error) {
    if (String(error.message).toLocaleLowerCase().indexOf(messagePart.toLocaleLowerCase()) !== -1) return;
    throw new Error('Неочікувана помилка: ' + error.message);
  }
  throw new Error('Очікувалася відмова із текстом: ' + messagePart);
}

function testDirectoryBackendStage6() {
  const marker = '__TEST_STAGE6_' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  const priceName = marker + '_price';
  const departmentName = marker + '_dept';
  const userName = marker + '_user';
  try {
    savePriceItem_({ name: priceName, workPrices: { 'Заправка': 1, 'Обслуговування': 2, 'Заправка+Обслуговування': 3 } }, 'Тест етапу 6');
    savePriceItem_({ name: priceName, workPrices: { 'Заправка': 1, 'Обслуговування': 2, 'Заправка+Обслуговування': 3 }, active: false }, 'Тест етапу 6');
    saveDepartment_({ name: departmentName }, 'Тест етапу 6');
    saveDepartment_({ name: departmentName, active: false }, 'Тест етапу 6');
    saveUser_({ name: userName, active: true }, 'Тест етапу 6');
    assertThrows_(function() { saveUser_({ name: userName.toUpperCase(), active: true }, 'Тест етапу 6'); }, 'вже зайняте');
    saveUser_({ name: userName, active: false }, 'Тест етапу 6');
    assertThrows_(function() {
      savePriceItem_({ name: marker + '_negative', workPrices: { 'Заправка': -1, 'Обслуговування': 0, 'Заправка+Обслуговування': 0 } }, 'Тест етапу 6');
    }, 'не менше нуля');
    Logger.log('OK: додавання й архівування прайсу/відділу/користувача, дублікат і від’ємна ціна відхилені.');
  } finally {
    withScriptLock_(function() {
      [[SHEETS.prices, 5], [SHEETS.departments, 2], [SHEETS.users, 3], [SHEETS.journal, JOURNAL_HEADERS.length]].forEach(function(spec) {
        const sheet = getSheet_(spec[0]);
        const rows = bodyValues_(sheet, spec[1]);
        for (let i = rows.length - 1; i >= 0; i--) {
          const rowText = rows[i].map(String).join(' ');
          if (rowText.indexOf(marker) !== -1) sheet.deleteRow(i + 2);
        }
      });
      invalidateDirectoryCaches_();
      invalidateUserSessionCache_(userName);
    });
  }
}

// ===== Тимчасова діагностика швидкодії. У продакшні DEBUG_TIMING = false. =====
// DEBUG_TIMING = true: кожен запит пише [perf] у лог (Apps Script → «Виконання» → doPost).
// Незалежно від прапорця запит із debug: true отримує ті самі кроки в полі _perf відповіді.
const DEBUG_TIMING = true;
let perf_ = null;

function perfBegin_(label, startedAt) {
  if (perf_) return;
  perf_ = { label: label, t0: startedAt || Date.now(), depth: 0, lines: [] };
}

// Додає _perf поверх звичайної відповіді лише для запиту з debug: true (копія, оригінал не змінюється).
function withPerf_(value, request) {
  const debug = request && (request.debug === true || request.debug === 'true' || request.debug === '1');
  if (!perf_ || !debug || !value || typeof value !== 'object') return value;
  const entries = perf_.lines.map(function(line) {
    return { step: line.label, ms: line.ms, at: line.at, depth: line.depth };
  });
  const respondedAt = Date.now();
  entries.push({ step: 'усього на сервері до JSON-відповіді', ms: respondedAt - perf_.t0, at: 0, depth: 0 });
  // Мітки годинника сервера (epoch мс): фронтенд оцінює з ними плече «до doPost» і «після doPost».
  return Object.assign({}, value, { _perf: entries, _perfClock: { serverReceivedAt: perf_.t0, serverRespondedAt: respondedAt } });
}

function perfLabel_(label) {
  if (perf_) perf_.label = label || perf_.label;
}

function perfNote_(text) {
  if (perf_) perf_.lines.push({ label: text, depth: perf_.depth, at: Date.now() - perf_.t0, ms: null });
}

function perfTime_(label, fn) {
  if (!perf_) return fn();
  const startedAt = Date.now();
  const line = { label: label, depth: perf_.depth, at: startedAt - perf_.t0, ms: 0 };
  perf_.lines.push(line);
  perf_.depth++;
  try { return fn(); }
  finally { line.ms = Date.now() - startedAt; perf_.depth--; }
}

function perfEnd_() {
  if (!perf_) return;
  const run = perf_;
  perf_ = null;
  if (!DEBUG_TIMING) return;
  const body = run.lines.map(function(line) {
    return new Array(line.depth + 2).join('  ') + line.label + (line.ms === null ? '' : ': ' + line.ms + ' мс');
  }).join('\n');
  console.log('[perf] ' + run.label + ' — усього ' + (Date.now() - run.t0) + ' мс\n' + body);
}

// Обгортає допоміжні функції таймером ззовні, не змінюючи їхнього коду.
// Обгортки ввімкнені завжди: без активного заміру (perf_ = null) вони одразу викликають оригінал.
(function wrapForTiming_() {
  const root = globalThis;
  [
    'cachedSession_', 'requireSessionFromSheet_', 'getLists_', 'getDirectoryLists_', 'ensureHeader_', 'ensureHeaderCached_',
    'findCartridge_', 'latestJournalForId_', 'findLatestCycle_', 'appendJournal_', 'pricesForName_',
    'invalidateCartridgeListCache_', 'invalidateStatsCache_', 'getCountsValues_'
  ].forEach(function(name) {
    const original = root[name];
    if (typeof original !== 'function') return;
    root[name] = function() {
      const args = arguments;
      if (!perf_) return original.apply(null, args);
      return perfTime_(name, function() { return original.apply(null, args); });
    };
  });
})();
