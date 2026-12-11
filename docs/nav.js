import { call, getSession, logout } from './api.js';

export const MENU_ITEMS = [
  { id: 'scan', label: 'Скан QR', icon: '▦', href: './scan.html', description: 'Обробити наступну дію картриджа', featured: true },
  { id: 'add', label: 'Додати + Друк QR', icon: '＋', href: './add.html', description: 'Зареєструвати картриджі й підготувати етикетки' },
  { id: 'work', label: 'Картриджі на заправці', icon: '↻', href: './cards.html?view=work', view: 'work', countKey: 'work', description: 'Картриджі, що зараз перебувають на заправці' },
  { id: 'ready', label: 'На видачу', icon: '✓', href: './ready.html', countKey: 'ready', description: 'Картриджі, що повернулися із заправки' },
  { id: 'stats', label: 'Статистика', icon: '▥', href: './stats.html', description: 'Заправки, витрати й середній час за періодом' },
  { id: 'journal', label: 'Журнал', icon: '≡', href: './journal.html', description: 'Історія змін і дій користувачів' },
  { id: 'directories', label: 'Довідники', icon: '⌘', href: './directories.html', description: 'Ціни, відділи, користувачі й повний список картриджів' }
];

function appUrl(path) { return new URL(path, import.meta.url).href; }

export function renderDashboardTiles(host) {
  if (!host) return;
  host.replaceChildren(...MENU_ITEMS.map(item => {
    const tile = document.createElement(item.href ? 'a' : 'div');
    tile.className = `dashboard-tile${item.featured ? ' tile-scan' : ''}${item.soon ? ' is-coming' : ''}`;
    if (item.href) tile.href = appUrl(item.href);
    if (item.countKey) tile.dataset.countKey = item.countKey;
    const icon = document.createElement('span');
    icon.className = 'tile-icon';
    icon.setAttribute('aria-hidden', 'true');
    icon.textContent = item.icon;
    const copy = document.createElement('span');
    copy.className = 'tile-copy';
    const title = document.createElement('strong'); title.textContent = item.label;
    const description = document.createElement('small'); description.textContent = item.description;
    copy.append(title, description);
    tile.append(icon, copy);
    if (item.countKey) {
      const count = document.createElement('span');
      count.className = `count-badge count-${item.countKey} is-empty hidden`;
      count.dataset.countBadge = item.countKey;
      count.setAttribute('aria-label', 'Кількість: 0');
      count.textContent = '0';
      tile.append(count);
    }
    if (item.soon) {
      const badge = document.createElement('span'); badge.className = 'coming-badge'; badge.textContent = 'скоро'; tile.append(badge);
    } else {
      const arrow = document.createElement('span'); arrow.className = 'tile-arrow'; arrow.setAttribute('aria-hidden', 'true'); arrow.textContent = '→'; tile.append(arrow);
    }
    return tile;
  }));
  const cached = readCountsCache();
  if (cached) applyCounts(cached.counts, cached.updatedAt);
}

const COUNTS_STORAGE_KEY = 'cartridgeCountsV1';
const COUNTS_MAX_AGE_MS = 20 * 1000;

export function applyCounts(counts, updatedAt = Date.now()) {
  if (!counts || typeof counts !== 'object') return;
  try {
    const serialized = JSON.stringify({ counts, updatedAt });
    localStorage.setItem(COUNTS_STORAGE_KEY, serialized);
  } catch (_) {
    try { sessionStorage.setItem(COUNTS_STORAGE_KEY, JSON.stringify({ counts, updatedAt })); }
    catch (_) { /* Keep displaying the current response in memory. */ }
  }
  ['work', 'ready', 'total'].forEach(key => {
    const value = Math.max(0, Number(counts[key]) || 0);
    document.querySelectorAll(`[data-count-badge="${key}"]`).forEach(badge => {
      badge.textContent = String(value);
      badge.classList.toggle('is-empty', value === 0);
      badge.classList.remove('count-work', 'count-ready', 'count-total');
      badge.classList.add(`count-${key}`);
      badge.classList.remove('hidden');
      badge.setAttribute('aria-label', `Кількість: ${value}`);
    });
  });
}

// Same rules as backend countsFromRows_(): rows without ID are skipped, status is trimmed.
export function countsFromCartridges(items) {
  const counts = { stock: 0, work: 0, ready: 0, issued: 0, total: 0 };
  (Array.isArray(items) ? items : []).forEach(item => {
    if (!item || !String(item.id || '').trim()) return;
    const status = String(item.status || '').trim();
    if (!status) return;
    counts.total++;
    if (status === 'на складі' || status === 'зареєстровано') counts.stock++;
    else if (status === 'на заправці') counts.work++;
    else if (status === 'заправлений на складі') counts.ready++;
    else if (status === 'виданий') counts.issued++;
  });
  return counts;
}

// Call after a fresh listCartridges response so badges equal the list rows.
export function applyCountsFromList(items) {
  applyCounts(countsFromCartridges(items));
}

function readCountsCache() {
  const stores = [];
  try { stores.push(localStorage); } catch (_) { /* Storage may be blocked. */ }
  try { stores.push(sessionStorage); } catch (_) { /* Storage may be blocked. */ }
  let latest = null;
  for (const storage of stores) {
    try {
      const value = JSON.parse(storage.getItem(COUNTS_STORAGE_KEY) || 'null');
      if (value && value.counts && Number(value.updatedAt) && (!latest || value.updatedAt > latest.updatedAt)) latest = value;
    } catch (_) { /* Try sessionStorage or refresh from the backend. */ }
  }
  return latest;
}

async function updateCountsInBackground() {
  const cached = readCountsCache();
  if (cached) applyCounts(cached.counts, cached.updatedAt);
  if (cached && Date.now() - cached.updatedAt < COUNTS_MAX_AGE_MS) return;
  if (!getSession()) return;
  try {
    const result = await call('getCounts');
    applyCounts(result.counts || result);
  } catch (_) {
    // Keep the last known counts if the backend is temporarily unavailable.
  }
}

function makeNavigation() {
  const session = getSession();
  const host = document.querySelector('[data-site-nav]');
  if (!host || !session) return;

  const header = document.createElement('header');
  header.className = 'app-nav';
  const inner = document.createElement('div');
  inner.className = 'app-nav-inner';
  const currentPage = window.location.pathname.split('/').pop() || 'index.html';
  const requestedView = new URLSearchParams(window.location.search).get('view');
  const currentView = currentPage === 'cards.html' ? 'work' : requestedView || '';

  const brand = document.createElement('a');
  brand.className = 'app-brand' + (currentPage === 'index.html' ? ' is-active' : '');
  brand.href = appUrl('./index.html');
  if (currentPage === 'index.html') brand.setAttribute('aria-current', 'page');
  brand.innerHTML = '<span class="brand-mark" aria-hidden="true">C</span><span>Картриджі</span>';

  const nav = document.createElement('nav');
  nav.className = 'app-nav-links';
  nav.setAttribute('aria-label', 'Головна навігація');
  MENU_ITEMS.forEach(item => {
    const element = document.createElement(item.href ? 'a' : 'span');
    const itemPage = item.href ? new URL(item.href, import.meta.url).pathname.split('/').pop() : '';
    const active = itemPage === currentPage && (!item.view || item.view === currentView);
    element.className = 'nav-link' + (active ? ' is-active' : '') + (item.soon ? ' is-disabled' : '');
    if (active) element.setAttribute('aria-current', 'page');
    if (item.href) element.href = appUrl(item.href);
    else element.setAttribute('aria-disabled', 'true');
    const icon = document.createElement('span');
    icon.className = 'nav-icon';
    icon.setAttribute('aria-hidden', 'true');
    icon.textContent = item.icon;
    const label = document.createElement('span');
    label.textContent = item.label;
    element.append(icon, label);
    if (item.countKey) {
      const count = document.createElement('small');
      count.className = `count-badge count-${item.countKey} is-empty hidden`;
      count.dataset.countBadge = item.countKey;
      count.setAttribute('aria-label', 'Кількість: 0');
      count.textContent = '0';
      element.append(count);
    }
    if (item.soon) {
      const badge = document.createElement('small');
      badge.textContent = 'скоро';
      element.append(badge);
    }
    nav.append(element);
  });

  const userMenu = makeUserMenu(session.name);
  const mobileMenu = document.createElement('details');
  mobileMenu.className = 'mobile-nav-menu';
  const mobileTrigger = document.createElement('summary');
  mobileTrigger.className = 'mobile-nav-trigger';
  mobileTrigger.setAttribute('aria-label', 'Відкрити меню');
  mobileTrigger.innerHTML = '<span class="burger-icon" aria-hidden="true"><i></i><i></i><i></i></span><span>Меню</span>';
  const mobilePanel = document.createElement('div');
  mobilePanel.className = 'mobile-nav-panel';
  const mobileNav = nav.cloneNode(true);
  mobileNav.classList.add('mobile-app-nav-links');
  mobileNav.addEventListener('click', event => {
    if (event.target.closest('a')) mobileMenu.open = false;
  });
  const mobileAccount = document.createElement('section');
  mobileAccount.className = 'mobile-nav-account';
  const mobileUser = document.createElement('strong');
  mobileUser.textContent = session.name;
  const changeUser = makeChangeUserButton();
  mobileAccount.append(mobileUser, changeUser);
  mobilePanel.append(mobileNav, mobileAccount);
  mobileMenu.append(mobileTrigger, mobilePanel);
  inner.append(brand, nav, userMenu, mobileMenu);
  header.append(inner);
  host.replaceChildren(header);
  updateCountsInBackground();
}

function makeChangeUserButton() {
  const button = document.createElement('button');
  button.type = 'button';
  button.textContent = 'Змінити користувача';
  button.addEventListener('click', async () => {
    button.disabled = true;
    try { await logout(); } catch (_) { /* Clear the local session even if the request fails. */ }
    window.location.assign('login.html');
  });
  return button;
}

function makeUserMenu(name) {
  const userMenu = document.createElement('details');
  userMenu.className = 'app-user-menu';
  const summary = document.createElement('summary');
  summary.innerHTML = '<span class="user-dot" aria-hidden="true"></span>';
  const userName = document.createElement('span');
  userName.className = 'user-name';
  userName.textContent = name;
  const chevron = document.createElement('span');
  chevron.className = 'user-chevron';
  chevron.setAttribute('aria-hidden', 'true');
  chevron.textContent = '⌄';
  summary.append(userName, chevron);
  const menu = document.createElement('div');
  menu.className = 'user-menu-popover';
  menu.append(makeChangeUserButton());
  userMenu.append(summary, menu);
  return userMenu;
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', makeNavigation, { once: true });
else makeNavigation();
