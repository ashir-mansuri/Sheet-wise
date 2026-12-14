/* App (app.js): progress, settings, motion, routing and screens. */
import { APP_NAME, COMPANY, COMPANY_SHORT, t } from './strings.js';
import { REGIONS, region as regionById, fillText } from './regions.js';
import { Grid } from './grid.js';
import { buildWorkbook, grade, starsFor, starterBook, gradeLab } from './grader.js';
import * as E from './engine.js';
import { writeWorkbook, readWorkbook, download } from './xlsx.js';
import L1 from './lessons-1.js';
import L2 from './lessons-2.js';
import L3 from './lessons-3.js';
import L4 from './lessons-4.js';
import L5 from './lessons-5.js';
import { mountStory, CHAPTERS, avatar, CHARACTERS, ROLES } from './story.js';
import { INTERVIEW_SETS, SHORTCUTS, PICK_KEYS } from './practice.js';

/* ================================================================== State */
const KEY = 'sheetwise:v1';
const DEFAULTS = { v: 1, region: null, theme: 'system', motion: 'system', keys: 'auto', name: '', preview: false, lessons: {}, caps: {}, recaps: [], story: { ch: {} }, last: null, review: {}, interview: {}, shortcuts: null };
function load() {
  try { const s = JSON.parse(localStorage.getItem(KEY)); return s && s.v === 1 ? { ...structuredClone(DEFAULTS), ...s } : structuredClone(DEFAULTS); } catch { return structuredClone(DEFAULTS); }
}
const S = load();
export function save() { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch { /* private mode: progress lasts for this visit */ } }

const LEVELS = [L1, L2, L3, L4, L5];
const REAL = LEVELS.filter((L) => !L.soon);
const INDEX = new Map(REAL.flatMap((L) => L.lessons.map((l) => [l.id, { lesson: l, L }])));
const lessonById = (id) => INDEX.get(id)?.lesson;
const levelOfLesson = (id) => INDEX.get(id)?.L;
const stepsFor = (l) => (l.lab ? ['hook', 'concept', 'watch', 'guided', 'challenge', 'lab', 'quiz', 'recap'] : ['hook', 'concept', 'watch', 'guided', 'challenge', 'quiz', 'recap']);
const R = () => regionById(S.region || 'US');
const isMac = /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);
const os = () => (S.keys === 'auto' ? (isMac ? 'mac' : 'win') : S.keys);
const lp = (id) => (S.lessons[id] ||= { step: 0, max: 0, done: false, stars: 0, hints: {}, passed: {}, quiz: {} });
const levelDone = (n) => { const L = LEVELS[n - 1]; return !!L && !L.soon && L.lessons.every((l) => S.lessons[l.id]?.done) && !!S.caps[n]?.done; };
const levelCount = (n) => { const L = LEVELS[n - 1]; return L.lessons.filter((l) => S.lessons[l.id]?.done).length + (S.caps[n]?.done ? 1 : 0); };
const placed = () => S.placement?.level || 1;
/** A level is open from the start (Level 1), after the level before it, or after placing into it. */
const levelOpen = (n) => S.preview || n === 1 || n <= placed() || levelDone(n - 1);
/** Story chapter N opens when Level N is complete, or when the placement test placed the student past it. */
export const storyUnlocked = (ch) => S.preview || levelDone(ch) || placed() > ch;

/* ================================================================== Motion */
const mq = matchMedia('(prefers-reduced-motion: reduce)');
export const reduced = () => S.motion === 'reduced' || (S.motion === 'system' && mq.matches);

/** A spring described by perceived duration and bounce, sampled into a CSS linear() curve. */
function springCurve(visual, bounce) {
  const zeta = 1 - bounce; const w0 = (2 * Math.PI) / visual;
  const x = (tt) => {
    if (zeta < 1) { const wd = w0 * Math.sqrt(1 - zeta * zeta); return 1 - Math.exp(-zeta * w0 * tt) * (Math.cos(wd * tt) + ((zeta * w0) / wd) * Math.sin(wd * tt)); }
    return 1 - Math.exp(-w0 * tt) * (1 + w0 * tt);
  };
  let T = visual * 2;
  for (let tt = visual * 0.8; tt < 4; tt += 0.01) {
    let ok = true;
    for (let u = tt; u < tt + 0.25; u += 0.02) if (Math.abs(1 - x(u)) > 0.002) { ok = false; break; }
    if (ok) { T = tt; break; }
  }
  const n = 40; const pts = [];
  for (let i = 0; i <= n; i++) pts.push(Number(x((T * i) / n).toFixed(4)));
  pts[n] = 1;
  return { easing: `linear(${pts.join(', ')})`, ms: Math.round(T * 1000) };
}
const SUPPORTS_LINEAR = CSS.supports('transition-timing-function', 'linear(0, 1)');
const SPRINGS = {};
for (const [name, d, b, fallback] of [['snappy', 0.25, 0, 'cubic-bezier(0.2, 0, 0, 1)'], ['standard', 0.4, 0.1, 'cubic-bezier(0.2, 0, 0, 1)'], ['gesture', 0.5, 0.15, 'cubic-bezier(0.05, 0.7, 0.1, 1)'], ['playful', 0.5, 0.3, 'cubic-bezier(0.34, 1.56, 0.64, 1)']]) {
  const c = springCurve(d, b);
  SPRINGS[name] = SUPPORTS_LINEAR ? c : { easing: fallback, ms: Math.round(d * 1000) };
  document.documentElement.style.setProperty(`--spring-${name}`, SPRINGS[name].easing);
  document.documentElement.style.setProperty(`--spring-${name}-ms`, SPRINGS[name].ms + 'ms');
}
/** Interruptible animation: a new one on the same element starts from wherever the old one is. */
export function anim(el, frames, { spring = 'standard', ms, easing, delay = 0 } = {}) {
  if (!el || reduced()) return null;
  (el._anims || []).forEach((a) => { try { a.commitStyles(); } catch { /* detached */ } a.cancel(); });
  const sp = SPRINGS[spring];
  const a = el.animate(frames, { duration: ms ?? sp.ms, easing: easing ?? sp.easing, delay, fill: 'backwards' });
  el._anims = [a];
  return a;
}
/** Two-edge spring for the pill indicator: the leading edge is snappy, the trailing edge lags, so it stretches. */
class EdgeSpring {
  constructor(onFrame) { this.l = { x: 0, v: 0, t: 0 }; this.r = { x: 0, v: 0, t: 0 }; this.onFrame = onFrame; this.raf = 0; }
  set(l, r, jump) {
    const right = l > this.l.t;
    this.l.t = l; this.r.t = r;
    this.lead = right ? this.r : this.l; this.trail = right ? this.l : this.r;
    if (jump || reduced()) { this.l.x = l; this.r.x = r; this.l.v = this.r.v = 0; this.onFrame(l, r); return; }
    if (!this.raf) { this.last = performance.now(); this.raf = requestAnimationFrame((ts) => this.tick(ts)); }
  }
  tick(ts) {
    const dt = Math.min(0.032, (ts - this.last) / 1000); this.last = ts;
    for (const [s, k, c] of [[this.lead, 632, 50], [this.trail, 195, 25]]) {
      const a = -k * (s.x - s.t) - c * s.v; s.v += a * dt; s.x += s.v * dt;
    }
    this.onFrame(this.l.x, this.r.x);
    const still = [this.l, this.r].every((s) => Math.abs(s.x - s.t) < 0.3 && Math.abs(s.v) < 4);
    if (still) { this.l.x = this.l.t; this.r.x = this.r.t; this.onFrame(this.l.x, this.r.x); this.raf = 0; return; }
    this.raf = requestAnimationFrame((n) => this.tick(n));
  }
}

/* ================================================================== DOM helpers */
export function h(tag, attrs = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v === null || v === undefined || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'text') el.textContent = v;
    else if (k === 'html') el.innerHTML = v;
    else if (k === 'style' && typeof v === 'object') { for (const [sk, sv] of Object.entries(v)) { if (sk.startsWith('--')) el.style.setProperty(sk, sv); else el.style[sk] = sv; } }
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const kid of kids.flat(Infinity)) if (kid !== null && kid !== undefined && kid !== false) el.append(kid.nodeType ? kid : document.createTextNode(kid));
  return el;
}
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
/** Tiny markdown: **bold** and `code`. */
export const md = (s) => esc(s).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>').replace(/`(.+?)`/g, '<code>$1</code>');
export const fill = (s, vars) => fillText(s, R(), vars);
const ICONS = {
  home: '<path d="M3 10.5 12 3l9 7.5"/><path d="M5 9.5V20h5v-6h4v6h5V9.5"/>',
  learn: '<path d="M4 19V6a2 2 0 0 1 2-2h13v15H6a2 2 0 0 0-2 2Z"/><path d="M8 8h7M8 12h5"/>',
  story: '<path d="M4 5h16v11H8l-4 4Z"/><path d="M8 9h8M8 12h5"/>',
  settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1Z"/>',
  back: '<path d="m15 18-6-6 6-6"/>', close: '<path d="M18 6 6 18M6 6l12 12"/>', arrow: '<path d="M5 12h14"/><path d="m13 6 6 6-6 6"/>',
  lock: '<rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V8a4 4 0 0 1 8 0v3"/>', flag: '<path d="M5 21V4"/><path d="M5 4h11l-2 4 2 4H5"/>',
  check: '<path d="M20 6 9 17l-5-5"/>', bulb: '<path d="M9 18h6M10 22h4"/><path d="M12 2a7 7 0 0 0-4 12.7V16h8v-1.3A7 7 0 0 0 12 2Z"/>',
  reset: '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/>', play: '<path d="m7 4 13 8-13 8Z"/>', skip: '<path d="m5 4 10 8-10 8Z"/><path d="M19 5v14"/>',
  compass: '<circle cx="12" cy="12" r="9"/><path d="m15.5 8.5-2 5-5 2 2-5Z"/>',
  cards: '<rect x="3" y="6" width="13" height="15" rx="2"/><path d="M8 3h11a2 2 0 0 1 2 2v12"/>',
  download: '<path d="M12 4v11"/><path d="m7 10 5 5 5-5"/><path d="M5 20h14"/>', upload: '<path d="M12 20V9"/><path d="m7 14 5-5 5 5"/><path d="M5 4h14"/>',
  print: '<path d="M7 9V3h10v6"/><rect x="3" y="9" width="18" height="8" rx="2"/><path d="M7 14h10v7H7Z"/>',
  globe: '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>',
  laptop: '<rect x="4" y="5" width="16" height="11" rx="1.5"/><path d="M2 19h20"/>',
  clock: '<circle cx="12" cy="13" r="8"/><path d="M12 9v4l2.5 2.5"/><path d="M9 2h6"/>',
  practice: '<path d="M6.5 6.5 17.5 17.5"/><path d="m21 21-1-1M3 3l1 1"/><path d="m18 22 4-4M2 6l4-4M3 10l7-7M14 21l7-7"/>',
  keyboard: '<rect x="2" y="6" width="20" height="12" rx="2"/><path d="M6 10h.01M10 10h.01M14 10h.01M18 10h.01M7 14h10"/>',
  flip: '<path d="M4 12a8 8 0 0 1 14-5.3L20 9"/><path d="M20 4v5h-5"/><path d="M20 12a8 8 0 0 1-14 5.3L4 15"/><path d="M4 20v-5h5"/>',
  star: '<path d="m12 2.8 2.8 5.8 6.3.9-4.6 4.4 1.1 6.3L12 17.3l-5.6 2.9 1.1-6.3L2.9 9.5l6.3-.9Z"/>', book: '<path d="M2 4h7a3 3 0 0 1 3 3v14a2 2 0 0 0-2-2H2Z"/><path d="M22 4h-7a3 3 0 0 0-3 3v14a2 2 0 0 1 2-2h8Z"/>',
};
export const icon = (name, cls = '') => `<svg class="ic ${cls}" viewBox="0 0 24 24" aria-hidden="true"><g fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${ICONS[name]}</g></svg>`;
export function stars(n, size = '') {
  return h('span', { class: `stars ${size}`, role: 'img', 'aria-label': t('a11y.stars', { n }) }, [0, 1, 2].map((i) => h('span', { class: 'star' + (i < n ? ' on' : ''), html: icon('star') })));
}
function ring(frac, label, cls = '') {
  const r = 20; const c = 2 * Math.PI * r;
  return h('span', { class: `ring ${cls}`, html: `<svg viewBox="0 0 48 48" aria-hidden="true"><circle cx="24" cy="24" r="${r}" class="ring-bg"/><circle cx="24" cy="24" r="${r}" class="ring-fg" style="stroke-dasharray:${c};stroke-dashoffset:${c * (1 - frac)}"/></svg>` }, h('span', { class: 'ring-label' }, label));
}
const versionTag = (v) => h('span', { class: 'tag' }, t('version.' + v));
let toastT;
export function toast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg; el.classList.add('is-on');
  clearTimeout(toastT); toastT = setTimeout(() => el.classList.remove('is-on'), 3200);
}

/* ================================================================== Theme and settings */
function applySettings() {
  const root = document.documentElement;
  if (S.theme === 'system') delete root.dataset.theme; else root.dataset.theme = S.theme;
  root.dataset.reduceMotion = String(reduced());
  const dark = S.theme === 'dark' || (S.theme === 'system' && matchMedia('(prefers-color-scheme: dark)').matches);
  const bar = { sepia: '#f4ecd8', contrast: '#ffffff' }[S.theme] || (dark ? '#0d0f12' : '#f3f1ec');
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', bar);
}
mq.addEventListener('change', applySettings);
matchMedia('(prefers-color-scheme: dark)').addEventListener('change', applySettings);

/* ================================================================== Router */
const TABS = ['home', 'learn', 'story', 'practice', 'settings'];
let current = null; let pendingShared = null; let uaTransition = false; let vtRunning = null;
const routeTable = [
  [/^#?\/?$/, () => screenHome(), 'home', 0],
  [/^#\/learn$/, () => screenLearn(), 'learn', 0],
  [/^#\/story$/, () => screenStoryMap(), 'story', 0],
  [/^#\/settings$/, () => screenSettings(), 'settings', 0],
  [/^#\/practice$/, () => screenPractice(), 'practice', 0],
  [/^#\/practice\/review$/, () => screenReview(), 'review', 1],
  [/^#\/practice\/interview\/(\w+)$/, (m) => screenInterview(m[1]), 'interview', 1],
  [/^#\/practice\/shortcuts$/, () => screenShortcuts(), 'shortcuts', 1],
  [/^#\/placement$/, () => screenPlacement(), 'placement', 1],
  [/^#\/cheatsheet$/, () => screenCheatSheet(), 'cheatsheet', 1],
  [/^#\/lesson\/(\d+\.\d+)(?:\?from=([\w-]+))?$/, (m) => screenLesson(m[1], m[2]), 'lesson', 1],
  [/^#\/capstone\/(\d+)$/, (m) => screenCapstone(Number(m[1])), 'capstone', 1],
  [/^#\/story\/(\d+)$/, (m) => screenChapter(Number(m[1])), 'chapter', 1],
];
export const go = (hash) => { if (location.hash === hash) route(); else location.hash = hash; };

addEventListener('popstate', (e) => { uaTransition = !!e.hasUAVisualTransition; });
addEventListener('hashchange', () => route());
document.addEventListener('click', (e) => {
  const a = e.target.closest('[data-vt]');
  pendingShared = a ? { el: a.querySelector('[data-vt-src]') || a, name: a.dataset.vt } : null;
});

function route() {
  const hash = location.hash || '#/';
  if (!S.region) { mount(screenOnboarding(), 'none', 'onboard', 0); return; }
  for (const [re, make, name, depth] of routeTable) {
    const m = re.exec(hash);
    if (!m) continue;
    let type = 'none';
    if (current) {
      if (depth > current.depth) type = 'push';
      else if (depth < current.depth) type = 'pop';
      else if (name !== current.name || hash !== current.hash) type = depth === 0 ? 'tab' : 'push';
    }
    const screen = make(m);
    mount(screen, type, name, depth, hash);
    return;
  }
  go('#/');
}

function mount(screen, type, name, depth, hash) {
  const view = document.getElementById('view');
  const prev = current;
  const shared = pendingShared; pendingShared = null;
  const update = () => {
    prev?.cleanup?.();
    view.replaceChildren(screen.el);
    current = { ...screen, name, depth, hash };
    document.body.dataset.depth = String(depth);
    document.title = screen.title ? `${screen.title} · ${APP_NAME}` : APP_NAME;
    updateNav(name);
    if (shared) {
      const target = screen.el.querySelector(`[data-vt-target="${shared.name}"]`);
      if (target) target.style.viewTransitionName = 'shared';
    }
    window.scrollTo(0, 0);
    screen.mounted?.();
  };
  const finish = () => {
    if (shared) { shared.el.style.viewTransitionName = ''; screen.el.querySelector('[style*="view-transition-name"]')?.style.removeProperty('view-transition-name'); }
    const focusEl = screen.el.querySelector('[data-autofocus]') || screen.el.querySelector('h1');
    if (focusEl && type !== 'none') { focusEl.setAttribute('tabindex', '-1'); focusEl.focus({ preventScroll: true }); }
  };
  vtRunning?.skipTransition?.();
  const skipMotion = reduced() || type === 'none' || uaTransition;
  uaTransition = false;
  if (!skipMotion && document.startViewTransition) {
    if (shared?.el?.isConnected) shared.el.style.viewTransitionName = 'shared';
    document.documentElement.dataset.nav = type;
    const vt = document.startViewTransition(update);
    vt.ready.catch(() => {}); vt.updateCallbackDone.catch(() => {});
    vtRunning = vt;
    vt.finished.finally(() => { if (vtRunning === vt) { vtRunning = null; delete document.documentElement.dataset.nav; } finish(); });
  } else {
    update();
    if (!skipMotion) {
      const from = type === 'push' ? 'translateX(40px)' : type === 'pop' ? 'translateX(-40px)' : 'translateY(10px)';
      anim(screen.el, [{ transform: from, opacity: 0 }, { transform: 'none', opacity: 1 }], { spring: type === 'tab' ? 'snappy' : 'standard' });
    }
    finish();
  }
}

/* ================================================================== Navigation: floating pill (phones) / rail (wide screens) */
let navSpring = null;
function buildNav() {
  const nav = document.getElementById('nav');
  const ind = h('span', { class: 'nav-ind', 'aria-hidden': 'true' });
  const items = TABS.map((tab) => h('a', { class: 'nav-item', href: tab === 'home' ? '#/' : `#/${tab}`, 'data-tab': tab }, h('span', { class: 'nav-icon', html: icon(tab) }), h('span', { class: 'nav-label' }, t('nav.' + tab))));
  nav.replaceChildren(h('a', { class: 'nav-brand', href: '#/', 'aria-label': APP_NAME, html: brandMark() }), h('div', { class: 'nav-items' }, ind, items));
  const host = nav.querySelector('.nav-items');
  navSpring = new EdgeSpring((l, r) => {
    const vertical = host.scrollHeight > host.clientHeight + 4 || getComputedStyle(host).flexDirection === 'column';
    if (vertical) ind.style.clipPath = `inset(${l}px 0 ${host.clientHeight - r}px 0 round 14px)`;
    else ind.style.clipPath = `inset(0 ${host.clientWidth - r}px 0 ${l}px round 999px)`;
  });
  addEventListener('resize', () => updateNav(current?.name, true));
  // N2: the pill minimizes after 24px of downward scroll on long pages, and returns after 12px up.
  let lastY = scrollY; let acc = 0;
  addEventListener('scroll', () => {
    const y = scrollY; const dy = y - lastY; lastY = y;
    const long = document.documentElement.scrollHeight > innerHeight * 2;
    if (!long || reduced()) { nav.classList.remove('is-min'); return; }
    acc = Math.sign(dy) === Math.sign(acc) ? acc + dy : dy;
    if (acc > 24) nav.classList.add('is-min');
    if (acc < -12) nav.classList.remove('is-min');
  }, { passive: true });
}
function updateNav(name, jump = false) {
  const nav = document.getElementById('nav');
  const host = nav.querySelector('.nav-items'); if (!host) return;
  const tab = ['lesson', 'capstone', 'placement', 'cheatsheet'].includes(name) ? 'learn' : name === 'chapter' ? 'story' : ['review', 'interview', 'shortcuts'].includes(name) ? 'practice' : name;
  host.querySelectorAll('.nav-item').forEach((a) => { if (a.dataset.tab === tab) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); });
  const active = host.querySelector(`[data-tab="${tab}"]`);
  host.querySelector('.nav-ind').hidden = !active;
  if (!active) return;
  const vertical = getComputedStyle(host).flexDirection === 'column';
  const first = !navSpring.inited; navSpring.inited = true;
  if (vertical) navSpring.set(active.offsetTop, active.offsetTop + active.offsetHeight, jump || first);
  else navSpring.set(active.offsetLeft, active.offsetLeft + active.offsetWidth, jump || first);
  const icn = active.querySelector('.nav-icon');
  if (!jump && !first) anim(icn, [{ transform: 'scale(0.82)' }, { transform: 'scale(1)' }], { spring: 'playful' });
}
function brandMark() {
  return `<svg viewBox="0 0 32 32" aria-hidden="true" class="brand-mark"><rect x="2" y="2" width="28" height="28" rx="8" class="bm-bg"/><rect x="8" y="8" width="7" height="7" rx="1.8" class="bm-c"/><rect x="17" y="8" width="7" height="7" rx="1.8" class="bm-c"/><rect x="8" y="17" width="7" height="7" rx="1.8" class="bm-c"/><rect x="17" y="17" width="7" height="7" rx="1.8" class="bm-a"/><circle cx="24.5" cy="24.5" r="2.4" class="bm-h"/></svg>`;
}

/* Root screens get a large title that hands off to a small bar title as you scroll (N9). */
function screenFrame({ title, sub, kicker, body, cls = '', vtTarget }) {
  const barTitle = h('div', { class: 'bar-title', 'aria-hidden': 'true' }, title);
  const bar = h('div', { class: 'topbar' }, h('a', { class: 'bar-brand', href: '#/', 'aria-label': APP_NAME, html: brandMark() }), barTitle);
  const head = h('header', { class: 'screen-head' }, kicker ? h('p', { class: 'kicker' }, kicker) : null, h('h1', { class: 'display', 'data-vt-target': vtTarget || null }, title), sub ? h('p', { class: 'lede' }, sub) : null);
  const el = h('div', { class: `screen ${cls}` }, bar, h('div', { class: 'content' }, head, body));
  const onScroll = () => {
    const hh = head.offsetHeight + 8;
    const p = Math.min(1, Math.max(0, scrollY / hh));
    barTitle.style.opacity = String(Math.max(0, (p - 0.7) / 0.3));
    bar.classList.toggle('is-scrolled', scrollY > 4);
  };
  return { el, mounted: () => { addEventListener('scroll', onScroll, { passive: true }); onScroll(); }, cleanup: () => removeEventListener('scroll', onScroll) };
}

/* ================================================================== Onboarding */
function regionSample(Rg) {
  return `${E.formatValue(1234.56, { type: 'currency' }, Rg)} · ${E.formatValue(123456, { type: 'number', decimals: 0 }, Rg)} · ${E.formatDate(46037, Rg)}`;
}
function regionCards(name, onPick) {
  return h('div', { class: 'radio-cards', role: 'radiogroup', 'aria-label': t('onboard.regionQ') }, Object.values(REGIONS).map((Rg) => h('label', { class: 'radio-card' },
    h('input', { type: 'radio', name, value: Rg.id, checked: (S.region || 'US') === Rg.id, onchange: () => onPick(Rg.id) }),
    h('span', { class: 'rc-title' }, Rg.label), h('span', { class: 'rc-sample' }, regionSample(Rg)))));
}
function screenOnboarding() {
  let pick = 'US';
  const el = h('div', { class: 'onboard' }, h('div', { class: 'onboard-card' },
    h('div', { class: 'onboard-mark', html: brandMark() }),
    h('p', { class: 'kicker' }, t('onboard.kicker', { app: APP_NAME })),
    h('h1', { class: 'display' }, t('onboard.title')),
    h('p', { class: 'lede' }, t('onboard.body')),
    h('h2', { class: 'h3' }, t('onboard.regionQ')),
    regionCards('onboard-region', (id) => { pick = id; }),
    h('p', { class: 'help' }, t('onboard.regionHelp')),
    h('button', { class: 'btn btn-primary btn-lg', onclick: () => { S.region = pick; save(); go('#/'); route(); } }, t('onboard.go'), h('span', { html: icon('arrow') }))));
  return { el, title: t('onboard.title') };
}

/* ================================================================== Home */
/** The one next thing to do: resume a lesson, the next lesson, a capstone, or the matching story chapter. */
function nextStep() {
  const last = S.last && lessonById(S.last);
  if (last && !S.lessons[last.id]?.done && levelOpen(levelOfLesson(last.id).level)) return { kind: 'lesson', lesson: last, resume: true };
  const firstIn = (L) => {
    const l = L.lessons.find((x) => !S.lessons[x.id]?.done);
    if (l) return { kind: 'lesson', lesson: l, resume: (S.lessons[l.id]?.max || 0) > 0 };
    if (!S.caps[L.level]?.done) return { kind: 'capstone', level: L.level };
    const ch = CHAPTERS[L.level - 1];
    if (ch?.scenes && storyUnlocked(L.level) && !S.story.ch[L.level]?.done) return { kind: 'story', ch: L.level };
    return null;
  };
  // Start from the level the placement test chose; fall back to anything still open below it.
  const start = Math.min(placed(), REAL.length);
  for (const L of [...REAL.filter((x) => x.level >= start), ...REAL.filter((x) => x.level < start)]) {
    if (!levelOpen(L.level)) continue;
    const n = firstIn(L); if (n) return n;
  }
  return { kind: 'done' };
}
/** The level the student is working in, for the Learn door. */
function currentLevel() {
  const n = nextStep();
  if (n.kind === 'lesson') return levelOfLesson(n.lesson.id).level;
  if (n.kind === 'capstone' || n.kind === 'story') return n.level || n.ch;
  return REAL[REAL.length - 1].level;
}
function screenHome() {
  const n = nextStep();
  let cont;
  const card = (href, vt, badge, kicker, title, meta) => h('a', { class: 'continue', href, 'data-vt': vt },
    h('span', { class: 'continue-badge', 'data-vt-src': vt ? true : null, ...(typeof badge === 'string' ? {} : badge) }, typeof badge === 'string' ? badge : null),
    h('span', { class: 'continue-body' }, h('span', { class: 'kicker' }, kicker), h('span', { class: 'continue-title' }, title), h('span', { class: 'continue-meta' }, meta)),
    h('span', { class: 'continue-go', html: icon('arrow') }));
  const anyDone = Object.values(S.lessons).some((x) => x.done);
  if (n.kind === 'lesson') {
    const l = n.lesson; const L = levelOfLesson(l.id);
    cont = card(`#/lesson/${l.id}`, `lesson-${l.id}`, l.id, n.resume ? t('home.continue') : anyDone || placed() > 1 ? t('home.next') : t('home.start'), l.title, `${t('learn.level', { n: L.level })} · ${t('lesson.meta', { min: l.minutes, version: t('version.' + l.version) })}`);
  } else if (n.kind === 'capstone') {
    const C = LEVELS[n.level - 1].capstone;
    cont = card(`#/capstone/${n.level}`, `cap-${n.level}`, { html: icon('flag') }, t('home.next'), C.title, `${t('learn.level', { n: n.level })} · ${t('learn.min', { n: C.minutes })}`);
  } else if (n.kind === 'story') {
    cont = card(`#/story/${n.ch}`, null, { html: icon('story') }, t('home.storyNext', { n: n.ch }), `${t('story.chapter', { n: n.ch })}: ${CHAPTERS[n.ch - 1].title}`, t('story.title'));
  } else cont = h('div', { class: 'continue is-done' }, h('span', { class: 'continue-badge', html: icon('check') }), h('span', { class: 'continue-body' }, h('span', { class: 'continue-title' }, t('home.allDone'))));

  const lv = currentLevel(); const LV = LEVELS[lv - 1];
  const total = LV.lessons.length + 1; const done = levelCount(lv);
  const role = S.story.title || ROLES[0];
  const unlocked = storyUnlocked(1);
  const doors = h('div', { class: 'doors' },
    h('a', { class: 'door door-learn', href: '#/learn', 'data-vt': 'door-learn' },
      h('span', { class: 'door-art door-levels', 'data-vt-src': true, 'aria-hidden': 'true' }, LEVELS.map((L) => h('span', { class: 'lv' },
        h('span', { class: 'lv-bar' }, h('span', { class: 'lv-fill', style: { transform: `scaleY(${levelCount(L.level) / (L.lessons.length + 1)})` } })),
        h('span', { class: 'lv-n' }, String(L.level))))),
      h('span', { class: 'door-title' }, t('home.learn.title')), h('span', { class: 'door-sub' }, t('home.learn.sub')),
      h('span', { class: 'door-meta' }, ring(done / total, `${lv}`, 'ring-sm'), `${t('learn.level', { n: lv })} · ${t('home.lessonsDone', { done, total })}`)),
    h('a', { class: 'door door-story', href: '#/story', 'data-vt': 'door-story' },
      h('span', { class: 'door-art door-cast', 'data-vt-src': true }, ['maya', 'rosa', 'glen', 'kevin'].map((id) => h('span', { class: 'cast', html: avatar(id) }))),
      h('span', { class: 'door-title' }, t('home.story.title')), h('span', { class: 'door-sub' }, t('home.story.sub')),
      h('span', { class: 'door-meta' }, unlocked ? h('span', { class: 'chip' }, t('home.storyRole', { role })) : h('span', { class: 'chip chip-muted', html: icon('lock') + ' ' + esc(t('home.storyLocked')) }))));
  const extras = h('div', { class: 'home-links' },
    !anyDone && !S.placement ? h('a', { class: 'link-card', href: '#/placement' }, h('span', { html: icon('compass') }), h('span', {}, h('strong', {}, t('home.placement')), h('span', {}, t('home.placementGo')))) : null,
    S.recaps.length ? h('a', { class: 'link-card', href: '#/cheatsheet', 'data-vt': 'cheatsheet' }, h('span', { 'data-vt-src': true, html: icon('cards') }), h('span', {}, h('strong', {}, t('home.cheatsheet')), h('span', {}, t('home.cheatsheetSub', { n: S.recaps.length })))) : null);
  const regionLine = h('p', { class: 'region-line' }, t('home.region', { region: R().label }), ' ', h('a', { href: '#/settings' }, t('home.change')));
  const f = screenFrame({ title: t('home.title'), sub: t('home.sub'), body: [cont, doors, extras.childElementCount ? extras : null, regionLine], cls: 'home' });
  return { ...f, title: t('nav.home') };
}

/* ================================================================== Learn: level map */
function screenLearn() {
  const tools = h('div', { class: 'learn-tools' },
    h('a', { class: 'chip chip-link', href: '#/placement', html: icon('compass') + ' ' + esc(t('learn.placement')) }),
    h('a', { class: 'chip chip-link', href: '#/cheatsheet', 'data-vt': 'cheatsheet', html: `<span data-vt-src>${icon('cards')}</span> ${esc(t('learn.cheatsheet'))}${S.recaps.length ? ` <span class="count">${S.recaps.length}</span>` : ''}` }),
    S.placement ? h('span', { class: 'muted small' }, t('learn.placed', { n: S.placement.level })) : null);
  const body = LEVELS.map((L) => {
    const head = (badge, sub) => h('div', { class: 'level-head' }, badge, h('div', {}, h('h2', { class: 'h2' }, `${t('learn.level', { n: L.level })} · ${L.title}`), h('p', { class: 'muted' }, sub)));
    if (L.soon) return h('section', { class: 'level is-soon' }, head(h('span', { class: 'level-badge', html: icon('lock') }), `${L.tier} · ${t('learn.soon')}`));
    if (!levelOpen(L.level)) {
      return h('section', { class: 'level is-locked' }, head(h('span', { class: 'level-badge', html: icon('lock') }), `${L.tier} · ${L.blurb}`),
        h('p', { class: 'level-lock' }, t('learn.unlockHint', { n: L.level - 1 }), ' ', h('a', { href: '#/placement' }, t('learn.placement'))));
    }
    const items = [...L.lessons.map((l) => ({ kind: 'lesson', l })), { kind: 'cap' }];
    const total = items.length; const done = levelCount(L.level);
    const next = items.find((x) => (x.kind === 'lesson' ? !S.lessons[x.l.id]?.done : !S.caps[L.level]?.done));
    const ol = h('ol', { class: 'path' }, items.map((x, i) => {
      if (x.kind === 'cap') {
        const c = S.caps[L.level];
        return h('li', { class: 'stop stop-cap' + (c?.done ? ' is-done' : '') + (next === x ? ' is-next' : ''), style: { '--i': i } },
          h('a', { class: 'stop-link', href: `#/capstone/${L.level}`, 'data-vt': `cap-${L.level}` },
            h('span', { class: 'stop-node', 'data-vt-src': true, html: icon('flag') }),
            h('span', { class: 'stop-text' }, h('span', { class: 'stop-title' }, L.capstone.title), h('span', { class: 'stop-meta' }, t('learn.min', { n: L.capstone.minutes }), c?.done ? stars(c.stars, 'sm') : null))));
      }
      const l = x.l; const p = S.lessons[l.id];
      return h('li', { class: 'stop' + (p?.done ? ' is-done' : '') + (next === x ? ' is-next' : ''), style: { '--i': i } },
        h('a', { class: 'stop-link', href: `#/lesson/${l.id}`, 'data-vt': `lesson-${l.id}` },
          h('span', { class: 'stop-node', 'data-vt-src': true }, ring(p?.done ? 1 : (p?.max || 0) / stepsFor(l).length, l.id)),
          h('span', { class: 'stop-text' }, h('span', { class: 'stop-title' }, l.title, l.star ? h('span', { class: 'key-dot', title: 'Key lesson' }) : null),
            h('span', { class: 'stop-meta' }, t('learn.min', { n: l.minutes }), versionTag(l.version), l.lab ? h('span', { class: 'tag tag-lab', title: t(`lab.${l.lab.where}`) }, t('step.lab')) : null, p?.done ? stars(p.stars, 'sm') : null))));
    }));
    return h('section', { class: 'level', id: `level-${L.level}` },
      head(ring(done / total, String(L.level), 'ring-lg level-badge'), `${L.tier} · ${t('learn.levelDone', { done, total })}`),
      ol);
  });
  const f = screenFrame({ title: t('learn.title'), sub: t('learn.sub'), body: [tools, ...body], cls: 'learn', vtTarget: 'door-learn' });
  return {
    ...f, title: t('learn.title'),
    mounted: () => {
      f.mounted(); drawPath(f.el);
      // Bring the level being worked on into view (Levels 2 and 3 sit below the fold).
      const lv = currentLevel();
      if (lv > 1) f.el.querySelector(`#level-${lv}`)?.scrollIntoView({ block: 'start', behavior: 'auto' });
    },
  };
}
/** Connect the lesson stops with a smooth path. */
function drawPath(root) {
  root.querySelectorAll('.path').forEach((ol) => {
    const nodes = [...ol.querySelectorAll('.stop-node')];
    if (nodes.length < 2) return;
    const box = ol.getBoundingClientRect();
    const pts = nodes.map((n) => { const r = n.getBoundingClientRect(); return [r.left - box.left + r.width / 2, r.top - box.top + r.height / 2]; });
    let d = `M${pts[0][0]} ${pts[0][1]}`;
    for (let i = 1; i < pts.length; i++) { const [x0, y0] = pts[i - 1]; const [x1, y1] = pts[i]; const my = (y0 + y1) / 2; d += ` C${x0} ${my} ${x1} ${my} ${x1} ${y1}`; }
    // Fill the line only through stops finished in order from the start.
    let doneCount = 0; for (const li of ol.querySelectorAll('.stop')) { if (li.classList.contains('is-done')) doneCount++; else break; }
    doneCount = Math.max(0, doneCount - 1);
    const wrap = document.createElement('div');
    wrap.innerHTML = `<svg class="path-line" aria-hidden="true" viewBox="0 0 ${box.width} ${box.height}" style="width:${box.width}px;height:${box.height}px"><path d="${d}" class="pl-bg"/><path d="${d}" class="pl-fg" pathLength="1" style="stroke-dasharray:1;stroke-dashoffset:${1 - doneCount / Math.max(1, nodes.length - 1)}"/></svg>`;
    const svg = wrap.firstChild;
    ol.querySelector('.path-line')?.remove();
    ol.prepend(svg);
  });
}
addEventListener('resize', () => { if (current?.name === 'learn') drawPath(current.el); });

/* ================================================================== Shared task view (lessons, capstone, story) */
/**
 * A task: prompt, hint ladder, grid, Check. opts: { R, vars, saved: { hints }, onHint, onPass, onFail, learn, hintWho, parts, tools }
 */
export function taskView(task, opts) {
  const Rg = opts.R || R();
  const f = (s) => fillText(s, Rg, opts.vars);
  let hintsUsed = opts.saved?.hints || 0;
  const wb = buildWorkbook(task.book, Rg, opts.vars);
  const hintList = h('ol', { class: 'hints', 'aria-live': 'polite' });
  const hintBtn = h('button', { type: 'button', class: 'btn', onclick: () => showHint(true) });
  const feedback = h('div', { class: 'feedback', role: 'status', hidden: true });
  const gridHost = h('div', { class: 'grid-host' });
  const checklist = opts.parts ? h('ul', { class: 'checklist' }, opts.parts.map((p) => h('li', { class: 'cl-item' }, h('span', { class: 'cl-dot', html: icon('check') }), h('span', {}, f(p.label))))) : null;
  const needsChart = JSON.stringify(task).includes('"chart"');
  const needsTable = JSON.stringify(task).includes('"table"');
  const needsNames = !!task.tools?.names || JSON.stringify(task).includes('"lambdaName"');
  const grid = new Grid(gridHost, { wb, start: task.start, mode: 'task', os: os(), reduced, tools: { chart: needsChart || opts.tools?.chart, table: needsTable || opts.tools?.table, names: needsNames || opts.tools?.names }, onChange: () => { feedback.classList.add('is-stale'); } });
  const showHint = (fresh) => {
    const hints = task.hints || [];
    if (fresh) { if (hintsUsed >= hints.length) return; hintsUsed++; opts.onHint?.(hintsUsed); }
    hintList.replaceChildren(...hints.slice(0, hintsUsed).map((hh, i) => {
      const li = h('li', { class: 'hint' }, opts.hintWho ? h('span', { class: 'hint-who', html: avatar(opts.hintWho) }) : h('span', { class: 'hint-n' }, String(i + 1)), h('span', { html: md(f(hh)) }));
      if (fresh && i === hintsUsed - 1) anim(li, [{ opacity: 0, transform: 'translateY(-6px) scale(0.98)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
      return li;
    }));
    hintBtn.innerHTML = icon('bulb') + ' ' + esc(opts.hintLabel || (hintsUsed ? t('btn.moreHint') : t('btn.hint'))) + (hints.length ? ` <span class="count">${hintsUsed}/${hints.length}</span>` : '');
    hintBtn.disabled = hintsUsed >= hints.length;
  };
  showHint(false);
  const check = () => {
    let result;
    if (opts.parts) {
      const results = opts.parts.map((p) => grade({ ...task, answers: p.answers, fill: p.fill, checks: p.checks }, grid.wb, Rg, opts.vars));
      [...checklist.children].forEach((li, i) => { const was = li.classList.contains('ok'); li.classList.toggle('ok', results[i].pass); if (results[i].pass && !was) anim(li.firstChild, [{ transform: 'scale(0.6)' }, { transform: 'scale(1)' }], { spring: 'playful' }); });
      const firstBad = results.find((r) => !r.pass);
      result = { pass: !firstBad, items: firstBad ? firstBad.items : results.flatMap((r) => r.items) };
    } else result = grade(task, grid.wb, Rg, opts.vars);
    renderFeedback(result);
    if (result.pass) opts.onPass?.(result, hintsUsed); else opts.onFail?.(result);
    return result;
  };
  const renderFeedback = (res) => {
    feedback.hidden = false; feedback.classList.remove('is-stale');
    const bad = res.items.find((i) => !i.ok);
    feedback.className = 'feedback ' + (res.pass ? 'ok' : 'bad');
    if (res.pass) {
      grid.flag(null);
      feedback.replaceChildren(h('div', { class: 'fb-icon', html: `<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="11" class="fb-circle"/><path d="M7 12.5l3.2 3.2L17 9" class="fb-tick" pathLength="1"/></svg>` }),
        h('div', { class: 'fb-body' }, h('p', { class: 'fb-title' }, t('g.passTitle')), opts.passNote ? h('p', {}, opts.passNote(hintsUsed)) : h('p', {}, t('g.pass'))));
    } else {
      const v = { ...bad.vars };
      if (v.order) v.order = t('g.order.' + v.order);
      if (v.dir) v.dir = t('g.dir.' + v.dir);
      if (v.format) v.format = t('grid.fmt.' + v.format).toLowerCase();
      let msg = t(bad.key, v);
      if (bad.key === 'g.error') msg += ' ' + t('error.' + v.code);
      const cellA1 = bad.cell && E.parseAddr(String(bad.cell).split(':')[0]);
      const cl = cellA1 && grid.sheet.get(cellA1.r, cellA1.c);
      feedback.replaceChildren(h('div', { class: 'fb-icon', html: icon('bulb') }), h('div', { class: 'fb-body' },
        h('p', { class: 'fb-title' }, opts.failTitle || t('g.failTitle')), h('p', { html: md(msg) }),
        cl?.kind === 'formula' ? h('button', { type: 'button', class: 'btn btn-sm', onclick: () => grid.openEvaluate(E.addr(cellA1.r, cellA1.c)) }, t('btn.evaluate')) : null));
      grid.flag(bad.cell ? String(bad.cell) : null);
    }
    anim(feedback, [{ opacity: 0, transform: 'translateY(-6px)' }, { opacity: 1, transform: 'none' }], { spring: res.pass ? 'playful' : 'snappy' });
    const r = feedback.getBoundingClientRect();
    if (r.top < 70 || r.bottom > innerHeight - 90) feedback.scrollIntoView({ block: 'center', behavior: reduced() ? 'auto' : 'smooth' });
  };
  const resetBtn = h('button', { type: 'button', class: 'btn btn-ghost', onclick: () => { grid.reset(buildWorkbook(task.book, Rg, opts.vars), task.start); feedback.hidden = true; checklist?.querySelectorAll('li').forEach((li) => li.classList.remove('ok')); } }, h('span', { html: icon('reset') }), t('btn.reset'));
  const checkBtn = h('button', { type: 'button', class: 'btn btn-primary', onclick: check }, t('btn.check'));
  const el = h('div', { class: 'task' },
    h('div', { class: 'task-prompt' }, h('p', { html: md(f(task.prompt)) })),
    checklist,
    h('div', { class: 'task-bar' }, opts.noHints ? null : hintBtn, opts.learn ? h('a', { class: 'btn btn-ghost', href: `#/lesson/${opts.learn}?from=${opts.from || ''}`, html: icon('book') + ' ' + esc(t('btn.learnThis')) }) : null, h('span', { class: 'spacer' }), resetBtn, checkBtn),
    opts.noHints ? null : hintList, feedback, gridHost);
  return { el, grid, check, destroy: () => grid.destroy() };
}

/* ================================================================== Lesson player */
function screenLesson(id, from) {
  const L = lessonById(id);
  if (!L || !levelOpen(levelOfLesson(id).level)) { setTimeout(() => go('#/learn'), 0); return { el: h('div') }; }
  const LV = levelOfLesson(id).level;
  const STEP_KEYS = stepsFor(L);
  const P = lp(id);
  S.last = id; save();
  const fromStory = /^story(\d)$/.exec(from || '');
  const backHref = fromStory ? `#/story/${fromStory[1]}` : '#/learn';
  let step = Math.min(P.step || 0, STEP_KEYS.length - 1);
  let view = null; let stepVT = null;
  const stage = h('div', { class: 'stage' });
  const segs = h('ol', { class: 'steps', 'aria-label': t('a11y.progress') });
  const nextBtn = h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: () => goStep(step + 1) });
  const backBtn = h('button', { type: 'button', class: 'btn btn-ghost btn-lg', onclick: () => goStep(step - 1) }, t('btn.back'));
  const foot = h('footer', { class: 'player-foot' }, backBtn, h('span', { class: 'foot-status', 'aria-live': 'polite' }), nextBtn);
  const header = h('header', { class: 'player-bar' },
    h('a', { class: 'icon-btn', href: backHref, 'aria-label': t('nav.close'), html: icon('close') }),
    h('span', { class: 'player-badge', 'data-vt-target': `lesson-${id}` }, id),
    h('div', { class: 'player-titles' }, h('span', { class: 'player-title' }, L.title), h('span', { class: 'player-step' })),
    segs);
  const el = h('div', { class: 'player' }, header, stage, foot);

  const renderSegs = () => {
    segs.replaceChildren(...STEP_KEYS.map((k, i) => h('li', {}, h('button', {
      type: 'button', class: 'seg' + (i < step ? ' done' : '') + (i === step ? ' now' : ''), disabled: i > P.max,
      'aria-label': `${t('step.' + k)}${i === step ? ' (current)' : ''}`, 'aria-current': i === step ? 'step' : null, onclick: () => goStep(i),
    }, h('span', { class: 'seg-fill' })))));
    header.querySelector('.player-step').textContent = `${t('step.of', { n: step + 1, total: STEP_KEYS.length })} · ${t('step.' + STEP_KEYS[step])}`;
  };
  const gate = (ok, msg = '') => { nextBtn.disabled = !ok; foot.querySelector('.foot-status').textContent = ok ? '' : msg; };
  const goStep = (n) => {
    if (n < 0) return;
    if (n >= STEP_KEYS.length) { go(backHref); return; }
    if (n > P.max + 1) return;
    const dir = n > step ? 'fwd' : 'back';
    step = n; P.step = n; P.max = Math.max(P.max, n); save();
    const swap = () => {
      view?.destroy?.();
      view = renderStep(STEP_KEYS[n]);
      stage.replaceChildren(view.el);
      renderSegs();
      backBtn.style.visibility = n === 0 ? 'hidden' : 'visible';
      const hd = view.el.querySelector('h2'); if (hd) { hd.setAttribute('tabindex', '-1'); hd.focus({ preventScroll: true }); }
      window.scrollTo({ top: 0 });
      view.mounted?.();
    };
    stepVT?.skipTransition?.();
    if (!reduced() && document.startViewTransition && el.isConnected) {
      document.documentElement.dataset.nav = dir;
      stepVT = document.startViewTransition(swap);
      stepVT.ready.catch(() => {}); stepVT.updateCallbackDone.catch(() => {});
      stepVT.finished.finally(() => { delete document.documentElement.dataset.nav; stepVT = null; });
    } else {
      swap();
      anim(view.el, [{ opacity: 0, transform: `translateX(${dir === 'fwd' ? 32 : -32}px)` }, { opacity: 1, transform: 'none' }]);
    }
  };

  const renderStep = (k) => {
    switch (k) {
      case 'hook': {
        gate(true); nextBtn.textContent = t('btn.start');
        return { el: h('section', { class: 'step-view hook' },
          h('p', { class: 'kicker' }, `${t('learn.level', { n: LV })} · ${t('step.hook')}`),
          h('h2', { class: 'hook-q display' }, fill(L.hook.question)),
          h('p', { class: 'lede' }, fill(L.hook.context)),
          h('p', { class: 'hook-meta' }, versionTag(L.version), h('span', {}, t('learn.min', { n: L.minutes })))) };
      }
      case 'concept': {
        gate(true); nextBtn.textContent = t('btn.next');
        const dg = diagram(L.concept.diagram);
        return { el: h('section', { class: 'step-view concept' },
          h('h2', { class: 'h1' }, fill(L.concept.title)),
          h('div', { class: 'concept-grid' }, h('ul', { class: 'concept-points' }, L.concept.points.map((p) => h('li', { html: md(fill(p)) }))), dg.el)),
        mounted: dg.play, destroy: dg.stop };
      }
      case 'watch': {
        gate(true); nextBtn.textContent = t('btn.next');
        const wb = buildWorkbook(L.watch.book, R());
        const host = h('div', { class: 'grid-host' });
        const grid = new Grid(host, { wb, mode: 'demo', os: os(), reduced, tools: { chart: L.watch.script.some((a) => a.do === 'chart'), table: LV >= 2, names: L.watch.script.some((a) => a.do === 'name' && a.formula) } });
        const replay = h('button', { type: 'button', class: 'btn', html: icon('reset') + ' ' + esc(t('btn.replay')) });
        const skip = h('button', { type: 'button', class: 'btn btn-ghost', html: icon('skip') + ' ' + esc(t('btn.skip')) });
        let stepResolve = null;
        const stepBtn = h('button', { type: 'button', class: 'btn btn-primary', onclick: () => stepResolve?.() }, t('btn.stepThrough'));
        const run = async () => {
          if (reduced()) {
            stepBtn.hidden = false; skip.hidden = true;
            await grid.demo(L.watch.script, { fill, instant: true, stepper: () => new Promise((res) => { stepResolve = res; }) });
            stepBtn.hidden = true;
          } else {
            stepBtn.hidden = true; skip.hidden = false;
            await grid.demo(L.watch.script, { fill });
          }
        };
        replay.onclick = () => { grid.stopDemo(); grid.reset(buildWorkbook(L.watch.book, R())); setTimeout(run, 50); };
        skip.onclick = () => grid.skipDemo();
        return { el: h('section', { class: 'step-view watch' },
          h('h2', { class: 'h2' }, t('step.watch')), h('p', { class: 'muted' }, reduced() ? t('lesson.reduced') : t('lesson.watchIntro')),
          h('div', { class: 'watch-controls' }, stepBtn, skip, replay), host),
        mounted: run, destroy: () => grid.destroy() };
      }
      case 'guided': case 'challenge': {
        const task = L[k];
        const passed = !!P.passed[k];
        gate(passed, t('lesson.passToContinue')); nextBtn.textContent = t('btn.next');
        const tv = taskView(task, {
          tools: { table: LV >= 2 },
          saved: { hints: P.hints[k] || 0 },
          onHint: (n) => { P.hints[k] = n; save(); },
          onPass: (res, hintsUsed) => {
            P.passed[k] = true;
            if (k === 'challenge') P.stars = Math.max(P.stars || 0, starsFor(hintsUsed));
            save(); gate(true);
            anim(nextBtn, [{ transform: 'scale(0.94)' }, { transform: 'scale(1)' }], { spring: 'playful' });
          },
          passNote: k === 'challenge' ? (n) => `${t('lesson.starsEarned', { n: starsFor(n) })} ${t('lesson.stars.' + starsFor(n))}` : null,
        });
        return { el: h('section', { class: 'step-view task-step' }, h('h2', { class: 'h2' }, t('step.' + k)), h('p', { class: 'muted' }, t(k === 'guided' ? 'lesson.guidedIntro' : 'lesson.challengeIntro')), tv.el), destroy: tv.destroy };
      }
      case 'lab': {
        nextBtn.textContent = t('btn.next');
        gate(!!P.passed.lab, t('lab.passToContinue'));
        return labView(L.lab, {
          passed: !!P.passed.lab, saved: P.labState || (P.labState = {}), save,
          onPass: () => { P.passed.lab = true; save(); gate(true); anim(nextBtn, [{ transform: 'scale(0.94)' }, { transform: 'scale(1)' }], { spring: 'playful' }); },
        });
      }
      case 'quiz': {
        nextBtn.textContent = t('btn.next');
        const answers = P.quiz;
        const total = L.quiz.length;
        const update = () => gate(Object.keys(answers).length >= total, t('quiz.answerAll'));
        update();
        const cards = L.quiz.map((q, qi) => {
          const why = h('p', { class: 'q-why', hidden: answers[qi] === undefined, html: md(fill(q.why)) });
          const opts = h('div', { class: 'q-opts', role: 'group', 'aria-label': fill(q.q).replace(/\*\*/g, '') });
          const verdict = h('p', { class: 'q-verdict', 'aria-live': 'polite' });
          const mark = () => {
            const a = answers[qi]; if (a === undefined) return;
            [...opts.children].forEach((b, i) => { b.disabled = true; b.classList.toggle('right', i === q.answer); b.classList.toggle('wrong', i === a && a !== q.answer); b.setAttribute('aria-pressed', String(i === a)); });
            verdict.textContent = a === q.answer ? t('quiz.correct') : t('quiz.wrong');
            verdict.className = 'q-verdict ' + (a === q.answer ? 'ok' : 'bad');
            why.hidden = false;
          };
          q.options.forEach((o, i) => opts.append(h('button', { type: 'button', class: 'q-opt', 'aria-pressed': 'false', onclick: () => {
            answers[qi] = i; save(); mark(); update();
            anim(why, [{ opacity: 0, transform: 'translateY(-4px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
          } }, h('span', { class: 'q-letter' }, 'ABCD'[i]), h('span', { html: md(fill(o)) }))));
          mark();
          return h('article', { class: 'q' + (q.spot ? ' is-spot' : '') }, q.spot ? h('span', { class: 'spot-tag' }, t('quiz.spot')) : null, h('p', { class: 'q-text', html: md(fill(q.q)) }), opts, verdict, why);
        });
        return { el: h('section', { class: 'step-view quiz' }, h('h2', { class: 'h2' }, t('step.quiz')), cards) };
      }
      case 'recap': {
        nextBtn.textContent = t('btn.finish');
        if (!P.done) { P.done = true; if (!S.recaps.includes(id)) S.recaps.push(id); save(); }
        gate(true);
        const sc = L.recap.shortcut; const k2 = os() === 'mac' ? sc.mac : sc.win;
        const st = stars(P.stars || 1, 'lg');
        return { el: h('section', { class: 'step-view recap' },
          h('div', { class: 'recap-top' }, h('h2', { class: 'h1' }, t('lesson.complete')), st, h('p', { class: 'muted' }, `${t('lesson.starsEarned', { n: P.stars || 1 })} ${t('lesson.stars.' + (P.stars || 1))}`)),
          h('div', { class: 'recap-card' },
            h('div', { class: 'rc-row' }, h('span', { class: 'kicker' }, t('recap.formula')), h('code', { class: 'rc-formula' }, L.recap.formula), h('p', { class: 'muted' }, fill(L.recap.formulaNote))),
            h('div', { class: 'rc-row' }, h('span', { class: 'kicker' }, t('recap.shortcut')), h('p', { class: 'rc-keys' }, k2.split('+').map((x, i) => [i ? h('span', { class: 'plus' }, '+') : null, h('kbd', {}, x)]), h('span', { class: 'muted' }, ' ' + sc.what)),
              h('p', { class: 'muted small' }, `${t('recap.win')}: ${sc.win} · ${t('recap.mac')}: ${sc.mac}`)),
            h('div', { class: 'rc-row' }, h('span', { class: 'kicker' }, t('recap.mistake')), h('p', {}, fill(L.recap.mistake)))),
          h('a', { class: 'saved-note', href: '#/cheatsheet', html: icon('check') + ' ' + esc(t('recap.saved')) })),
        mounted: () => {
          // Peak-end: the stars pop in one after another (static under reduced motion).
          [...st.children].forEach((s, i) => anim(s, [{ transform: 'scale(0.3) rotate(-20deg)', opacity: 0 }, { transform: 'none', opacity: 1 }], { spring: 'playful', delay: 120 + i * 110 }));
        } };
      }
      default: return { el: h('div') };
    }
  };
  return {
    el, title: L.title,
    mounted: () => { goStepInitial(); },
    cleanup: () => { view?.destroy?.(); },
  };
  function goStepInitial() {
    view = renderStep(STEP_KEYS[step]); stage.replaceChildren(view.el); renderSegs();
    backBtn.style.visibility = step === 0 ? 'hidden' : 'visible';
    view.mounted?.();
  }
}

/* ================================================================== Capstone */
function screenCapstone(level) {
  const C = LEVELS[level - 1]?.capstone;
  if (!C || !levelOpen(level)) { setTimeout(() => go('#/learn'), 0); return { el: h('div') }; }
  const st = (S.caps[level] ||= { done: false, stars: 0, hints: 0 });
  const header = h('header', { class: 'player-bar' },
    h('a', { class: 'icon-btn', href: '#/learn', 'aria-label': t('nav.close'), html: icon('close') }),
    h('span', { class: 'player-badge cap', 'data-vt-target': `cap-${level}`, html: icon('flag') }),
    h('div', { class: 'player-titles' }, h('span', { class: 'player-title' }, C.title), h('span', { class: 'player-step' }, t('lesson.capIntro'))));
  const done = h('div', { class: 'cap-done', hidden: !st.done });
  const showDone = () => {
    done.hidden = false;
    const s = stars(st.stars, 'lg');
    const toStory = CHAPTERS[level - 1]?.scenes && storyUnlocked(level);
    done.replaceChildren(h('h2', { class: 'h1' }, t('lesson.complete')), s, h('p', { class: 'muted' }, t('lesson.starsEarned', { n: st.stars })),
      h('a', { class: 'btn btn-primary btn-lg', href: toStory ? `#/story/${level}` : '#/learn' }, toStory ? `${t('story.chapter', { n: level })}: ${CHAPTERS[level - 1].title} →` : t('btn.backToMap')));
    [...s.children].forEach((x, i) => anim(x, [{ transform: 'scale(0.3)', opacity: 0 }, { transform: 'none', opacity: 1 }], { spring: 'playful', delay: 100 + i * 110 }));
  };
  // An interview-style capstone can run against a clock. It is a guide only: time running out never blocks the task.
  let timerEl = null; let tick = 0; let updTimer = () => {};
  if (C.timer) {
    const label = h('span', { class: 'timer-val' });
    const startBtn = h('button', { type: 'button', class: 'btn btn-sm btn-primary', onclick: () => { st.timerAt = Date.now(); delete st.tookMs; save(); updTimer(); } }, t('cap.timerStart', { n: C.timer }));
    const resetBtn = h('button', { type: 'button', class: 'btn btn-sm btn-ghost', onclick: () => { delete st.timerAt; delete st.tookMs; save(); updTimer(); } }, t('cap.timerReset'));
    timerEl = h('div', { class: 'cap-timer', role: 'timer', 'aria-live': 'off' }, h('span', { html: icon('clock') }), label, startBtn, resetBtn);
    updTimer = () => {
      startBtn.hidden = !!st.timerAt; resetBtn.hidden = !st.timerAt; timerEl.classList.remove('is-over', 'is-low');
      if (!st.timerAt) { label.textContent = t('cap.timerIdle', { n: C.timer }); return; }
      if (st.tookMs) { label.textContent = t('cap.timerTook', { m: Math.max(1, Math.round(st.tookMs / 60000)), n: C.timer }); return; }
      const left = C.timer * 60000 - (Date.now() - st.timerAt);
      if (left <= 0) { label.textContent = t('cap.timerOver'); timerEl.classList.add('is-over'); return; }
      const m = Math.floor(left / 60000); const sec = Math.floor((left % 60000) / 1000);
      label.textContent = t('cap.timerLeft', { time: `${m}:${String(sec).padStart(2, '0')}` });
      timerEl.classList.toggle('is-low', left < 5 * 60000);
    };
    updTimer(); tick = setInterval(updTimer, 1000);
  }
  const tv = taskView(C.task, {
    parts: C.task.parts, tools: { chart: true, table: level >= 2 }, saved: { hints: st.hints },
    onHint: (n) => { st.hints = n; save(); },
    onPass: (_, hintsUsed) => {
      st.done = true; st.stars = Math.max(st.stars, starsFor(hintsUsed));
      if (st.timerAt && !st.tookMs) st.tookMs = Date.now() - st.timerAt;
      save(); updTimer(); showDone();
    },
    passNote: (n) => `${t('lesson.starsEarned', { n: starsFor(n) })}`,
  });
  const el = h('div', { class: 'player cap' }, header, h('div', { class: 'stage' }, h('section', { class: 'step-view' },
    h('p', { class: 'kicker' }, `${t('learn.level', { n: level })} · ${t('learn.capstone')}`),
    h('h2', { class: 'h1' }, C.title), h('p', { class: 'lede' }, fill(C.intro)), timerEl, tv.el, done)));
  if (st.done) setTimeout(showDone, 0);
  return { el, title: C.title, cleanup: () => { clearInterval(tick); tv.destroy(); } };
}

/* ================================================================== Story map and chapter */
function meterView(m) {
  const fmt = { cash: (v) => E.formatValue(v, { type: 'currency', decimals: 0 }, REGIONS.US), happy: (v) => `${Math.round(v)}%`, stock: (v) => `${Math.round(v)}%` };
  return h('div', { class: 'meters' }, ['cash', 'happy', 'stock'].map((k) => h('div', { class: `meter m-${k}` },
    h('span', { class: 'meter-label' }, t('story.' + k)), h('span', { class: 'meter-value' }, fmt[k](m[k])),
    h('span', { class: 'meter-bar' }, h('span', { style: { transform: `scaleX(${k === 'cash' ? Math.min(1, m[k] / 80000) : m[k] / 100})` } })))));
}
function screenStoryMap() {
  const st = S.story;
  const meters = st.meters || CHAPTERS[0].startMeters;
  const body = [
    h('div', { class: 'story-hero' }, h('div', { class: 'cast-row' }, Object.keys(CHARACTERS).map((id) => h('figure', { class: 'cast-fig' }, h('span', { html: avatar(id) }), h('figcaption', {}, h('strong', {}, CHARACTERS[id].name), h('span', {}, CHARACTERS[id].role))))),
      h('p', { class: 'chip' }, t('home.storyRole', { role: st.title || ROLES[0] }))),
    h('h2', { class: 'h3' }, t('story.meters')), meterView(meters),
    h('ol', { class: 'chapters' }, CHAPTERS.map((c, i) => {
      const n = i + 1; const prog = st.ch[n]; const avail = !!c.scenes; const open = avail && storyUnlocked(n);
      const status = !avail ? t('story.soon') : !open ? t('story.locked', { n }) : prog?.done ? t('story.replay') : prog?.scene ? t('story.resume') : t('story.start');
      const inner = [h('span', { class: 'ch-num' }, String(n)), h('span', { class: 'ch-body' }, h('span', { class: 'ch-title' }, c.title), h('span', { class: 'ch-meta' }, `${c.month} · ${c.blurb}`)), h('span', { class: 'ch-status' + (open ? '' : ' muted') }, open ? null : h('span', { html: icon('lock') }), status)];
      return h('li', { class: 'chapter' + (open ? '' : ' is-locked') + (prog?.done ? ' is-done' : '') }, open ? h('a', { class: 'chapter-link', href: `#/story/${n}` }, inner) : h('div', { class: 'chapter-link' }, inner));
    })),
    h('p', { class: 'help' }, `${t('story.usNote')} ${t('story.examples')}`),
  ];
  const f = screenFrame({ title: t('story.title'), sub: t('story.sub'), body, cls: 'story', vtTarget: 'door-story' });
  return { ...f, title: t('nav.story') };
}
function screenChapter(n) {
  if (!storyUnlocked(n) || !CHAPTERS[n - 1]?.scenes) { setTimeout(() => go('#/story'), 0); return { el: h('div') }; }
  const host = h('div', { class: 'player story-player' });
  const ctl = mountStory(host, { n, S, save, go, h, md, icon, anim, reduced, taskView, stars, toast, meterView, t, os, storyUnlocked });
  return { el: host, title: CHAPTERS[n - 1].title, cleanup: () => ctl.destroy(), mounted: () => ctl.start() };
}

/* ================================================================== Real Excel lab */
/**
 * A lab: steps, starter file download, upload and check, a self-check rubric, and (for desktop-only labs)
 * an animated walkthrough with two questions so students without desktop Excel can still pass.
 */
function labView(lab, o) {
  const Rg = R();
  const f = (x) => fillText(x, Rg);
  const st = o.saved;
  let passedNow = o.passed;
  const status = h('p', { class: 'lab-status', role: 'status' });
  const complete = () => (st.uploadPass && (!lab.rubric || (st.rubric || []).filter(Boolean).length === lab.rubric.length)) || st.walkPass || st.skipped;
  const maybePass = () => {
    if (st.uploadPass && !complete()) status.textContent = t('lab.needRubric');
    if (!complete()) return;
    status.textContent = st.walkPass && !st.uploadPass ? t('lab.walkPass') : t('lab.pass');
    status.classList.add('ok');
    if (!passedNow) { passedNow = true; o.onPass(); }
  };

  const where = h('p', { class: 'lab-meta' },
    h('span', { class: `chip lab-where lab-${lab.where}`, html: icon(lab.where === 'web' ? 'globe' : 'laptop') + ' ' + esc(t('lab.' + lab.where)) }),
    h('span', { class: 'muted small' }, t('lab.checked')));
  const steps = h('ol', { class: 'lab-steps' }, lab.steps.map((x) => h('li', { html: md(f(x)) })));
  const dl = h('button', { type: 'button', class: 'btn btn-primary', onclick: () => {
    download(writeWorkbook(starterBook(lab, Rg)), `Sheetwise lab ${lab.id.replace(/-lab$/, '')}.xlsx`);
    anim(dl, [{ transform: 'scale(0.95)' }, { transform: 'scale(1)' }], { spring: 'playful' });
  } }, h('span', { html: icon('download') }), t('lab.download'));

  /* Upload and check */
  const results = h('ul', { class: 'lab-results', 'aria-live': 'polite' });
  const resultsHead = h('p', { class: 'kicker', hidden: true });
  const inputId = `lab-file-${lab.id}`;
  const input = h('input', { type: 'file', id: inputId, class: 'visually-hidden', accept: '.xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel.sheet.macroEnabled.12' });
  const drop = h('label', { class: 'lab-drop', for: inputId },
    h('span', { class: 'lab-drop-icon', html: icon('upload') }), h('span', {}, h('strong', {}, t('lab.upload')), h('span', { class: 'muted small' }, t('lab.drop'))));
  const showResults = (res, name) => {
    resultsHead.hidden = false; resultsHead.textContent = t('lab.results', { file: name });
    results.replaceChildren(...res.items.map((it, i) => {
      const li = h('li', { class: 'lab-item ' + (it.ok ? 'ok' : 'bad') }, h('span', { class: 'lab-dot', html: icon(it.ok ? 'check' : 'close') }), h('span', { html: md(t(it.key, it.vars)) }));
      anim(li, [{ opacity: 0, transform: 'translateY(4px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy', delay: i * 60 });
      return li;
    }));
  };
  const handle = async (file) => {
    if (!file) return;
    results.replaceChildren(h('li', { class: 'lab-item' }, t('lab.reading', { file: file.name })));
    try {
      const book = await readWorkbook(await file.arrayBuffer());
      const res = gradeLab(lab, book, Rg);
      st.uploadPass = st.uploadPass || res.pass; st.file = file.name; st.items = res.items; o.save();
      showResults(res, file.name);
      maybePass();
    } catch {
      results.replaceChildren(h('li', { class: 'lab-item bad' }, h('span', { class: 'lab-dot', html: icon('close') }), h('span', {}, t('lab.badFile'))));
    }
  };
  input.addEventListener('change', () => handle(input.files[0]));
  drop.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('is-over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('is-over'));
  drop.addEventListener('drop', (e) => { e.preventDefault(); drop.classList.remove('is-over'); handle(e.dataTransfer.files[0]); });
  if (st.items) showResults({ items: st.items }, st.file);

  /* Self-check rubric */
  st.rubric ||= [];
  const rubric = lab.rubric ? h('fieldset', { class: 'lab-rubric' }, h('legend', { class: 'h3' }, t('lab.rubric')), h('p', { class: 'muted small' }, t('lab.rubricHelp')),
    lab.rubric.map((r, i) => h('label', { class: 'check-row' }, h('input', { type: 'checkbox', checked: !!st.rubric[i], onchange: (e) => { st.rubric[i] = e.target.checked; o.save(); maybePass(); } }), h('span', { html: md(f(r)) })))) : null;

  /* Desktop-only: walkthrough and two questions instead */
  let walk = null;
  const walkHost = h('div', { class: 'lab-walk', hidden: true });
  const walkBtn = lab.walkthrough ? h('button', { type: 'button', class: 'btn btn-ghost', onclick: () => {
    walkHost.hidden = false; walkBtn.hidden = true;
    walk = walkthrough(lab.walkthrough);
    const qs = lab.check.map((q, qi) => {
      const verdict = h('p', { class: 'q-verdict', 'aria-live': 'polite' });
      const opts = h('div', { class: 'q-opts', role: 'group', 'aria-label': q.q }, q.options.map((op, i) => h('button', { type: 'button', class: 'q-opt', 'aria-pressed': 'false', onclick: (e) => {
        [...opts.children].forEach((b) => { b.classList.remove('right', 'wrong'); b.setAttribute('aria-pressed', 'false'); });
        e.currentTarget.setAttribute('aria-pressed', 'true');
        const right = i === q.answer;
        e.currentTarget.classList.add(right ? 'right' : 'wrong');
        verdict.textContent = right ? t('quiz.correct') : t('lab.walkWrong'); verdict.className = 'q-verdict ' + (right ? 'ok' : 'bad');
        (st.walkAns ||= [])[qi] = right; o.save();
        if (lab.check.every((_, k) => st.walkAns[k])) { st.walkPass = true; o.save(); maybePass(); }
      } }, h('span', { class: 'q-letter' }, 'ABCD'[i]), h('span', {}, op))));
      return h('article', { class: 'q' }, h('p', { class: 'q-text' }, q.q), opts, verdict);
    });
    walkHost.replaceChildren(h('h3', { class: 'h3' }, t('lab.walk')), h('p', { class: 'muted' }, t('lab.walkIntro')), walk.el, h('h3', { class: 'h3' }, t('lab.walkCheck')), ...qs);
    anim(walkHost, [{ opacity: 0, transform: 'translateY(8px)' }, { opacity: 1, transform: 'none' }], { spring: 'standard' });
    walk.play();
  } }, h('span', { html: icon('play') }), `${t('lab.noDesktop')} ${t('lab.noDesktopGo')}`) : null;

  const skip = S.preview ? h('button', { type: 'button', class: 'btn btn-ghost btn-sm', onclick: () => { st.skipped = true; o.save(); maybePass(); } }, t('lab.previewSkip')) : null;
  const el = h('section', { class: 'step-view lab' },
    h('h2', { class: 'h2' }, `${t('step.lab')}: ${lab.title}`), where, h('p', { class: 'lede' }, f(lab.intro)),
    h('div', { class: 'lab-grid' },
      h('div', { class: 'card lab-card' }, h('h3', { class: 'h3' }, t('lab.steps')), steps, h('div', { class: 'lab-dl' }, dl, h('p', { class: 'muted small' }, t('lab.downloadHelp')))),
      h('div', { class: 'card lab-card' }, drop, input, h('p', { class: 'muted small' }, t('lab.uploadHelp')), resultsHead, results, rubric)),
    status, h('div', { class: 'lab-alt' }, walkBtn, skip), walkHost,
    lab.docs ? h('p', { class: 'muted small lab-docs' }, lab.docs) : null);
  if (passedNow) { status.textContent = t('lab.pass'); status.classList.add('ok'); }
  return { el, destroy: () => walk?.stop() };
}

/** A mock of desktop Excel, stepping through the lab: ribbon tabs and buttons, the PivotTable field list, menus, charts. */
function walkthrough(steps) {
  const tabs = ['Home', 'Insert', 'Data', ...new Set(steps.filter((x) => x.tab && !['Home', 'Insert', 'Data'].includes(x.tab)).map((x) => x.tab))];
  const tabEls = tabs.map((x) => h('span', { class: 'wt-tab' }, x));
  const btnRow = h('div', { class: 'wt-btns' });
  const sheet = h('div', { class: 'wt-sheet' }, Array.from({ length: 6 }, (_, r) => h('div', { class: 'wt-row' }, Array.from({ length: 5 }, (_, c) => h('span', { class: 'wt-cell' + (r === 0 ? ' hd' : '') })))));
  const fields = [...new Set(steps.filter((x) => x.pane).map((x) => x.pane[0]))];
  const areaNames = ['Filters', 'Columns', 'Rows', 'Values'];
  const areas = Object.fromEntries(areaNames.map((a) => [a, h('div', { class: 'wt-area' }, h('span', { class: 'wt-area-name' }, a))]));
  const fieldEls = Object.fromEntries(fields.map((x) => [x, h('span', { class: 'wt-field' }, h('span', { class: 'wt-box' }), x)]));
  const pane = h('div', { class: 'wt-pane', hidden: !fields.length }, h('p', { class: 'wt-pane-title' }, 'PivotTable Fields'), h('div', { class: 'wt-fields' }, Object.values(fieldEls)), h('div', { class: 'wt-areas' }, Object.values(areas)));
  const overlay = h('div', { class: 'wt-overlay' });
  const say = h('p', { class: 'wt-say', 'aria-live': 'polite' });
  const counter = h('span', { class: 'muted small' });
  let i = -1; let timer = null;
  const prev = h('button', { type: 'button', class: 'btn btn-sm', onclick: () => show(i - 1) }, t('btn.back'));
  const next = h('button', { type: 'button', class: 'btn btn-sm btn-primary', onclick: () => show(i + 1) }, t('btn.next'));
  const win = h('div', { class: 'wt-window', 'aria-hidden': 'true' },
    h('div', { class: 'wt-title' }, h('span', { class: 'wt-dots' }, h('i'), h('i'), h('i')), 'Book1'),
    h('div', { class: 'wt-tabs' }, tabEls), btnRow, h('div', { class: 'wt-body' }, h('div', { class: 'wt-main' }, sheet, overlay), pane));
  const comboSvg = () => `<svg viewBox="0 0 214 96" class="wt-combo"><g class="wt-cols">${[30, 28, 34, 36, 38, 37, 46, 42, 41, 45, 57, 66].map((v, k) => `<rect x="${12 + k * 15}" y="${86 - v}" width="9" height="${v}" rx="1.5" style="--k:${k}"/>`).join('')}</g><path class="wt-line" pathLength="1" d="${[21, 19, 24, 25, 27, 26, 33, 29, 28, 31, 40, 46].map((v, k) => `${k ? 'L' : 'M'}${16 + k * 15} ${80 - v * 1.4}`).join(' ')}"/><g class="wt-axis2">${[0, 1, 2].map((k) => `<text x="194" y="${88 - k * 30}">${k * 25}k</text>`).join('')}</g></svg>`;
  const sparkRows = () => `<div class="wt-sparks">${[[210, 260, 240, 380], [520, 480, 610, 890], [300, 340, 330, 410], [190, 150, 170, 220]].map((r) => { const mx = Math.max(...r); const mn = Math.min(...r); return `<div class="wt-spark-row"><span></span><span></span><span></span><span></span><svg viewBox="0 0 60 20"><path pathLength="1" d="${r.map((v, k) => `${k ? 'L' : 'M'}${4 + k * 17} ${17 - ((v - mn) / (mx - mn || 1)) * 14}`).join(' ')}"/></svg></div>`; }).join('')}</div>`;
  const placed = new Set();
  const miniPivot = (vals, cols, pct) => {
    const cities = R().cities.slice(0, 4); const months = cols ? ['Jan', 'Feb', 'Mar'] : [];
    const data = [[2140, 1880, 2410], [1720, 2030, 1650], [1980, 1540, 2260], [1410, 1690, 1850]];
    const grand = data.flat().reduce((a, b) => a + b, 0);
    const show = (v) => (!vals ? '' : pct ? `${((v / grand) * 100).toFixed(1)}%` : v.toLocaleString('en-US'));
    const row = (label, nums, cls = '') => h('tr', { class: cls }, h('th', {}, label), (cols ? nums : []).map((n) => h('td', {}, show(n))), h('td', {}, show(nums.reduce((a, b) => a + b, 0))));
    return h('table', { class: 'wt-pivot' },
      h('tr', { class: 'hd' }, h('th', {}, 'Row Labels'), months.map((m) => h('th', {}, m)), h('th', {}, vals ? (pct ? '% of Grand Total' : 'Sum of Revenue') : '')),
      cities.map((c, j) => row(c, data[j])), row('Grand Total', [0, 1, 2].map((m) => data.reduce((a, r) => a + r[m], 0)), 'tot'));
  };
  function render(k) {
    const stp = steps[k];
    // Rebuild the state up to this step, so Back works.
    placed.clear();
    for (let j = 0; j <= k; j++) if (steps[j].pane) placed.add(steps[j].pane.join('|'));
    let activeTab = 'Home';
    for (let j = 0; j <= k; j++) if (steps[j].tab) activeTab = steps[j].tab;
    tabEls.forEach((el2) => el2.classList.toggle('on', el2.textContent === activeTab));
    const buttons = [...new Set(steps.filter((x) => x.tab === activeTab && x.button).map((x) => x.button))];
    const filler = { Home: ['Paste', 'Bold', 'Number Format'], Insert: ['Table', 'Chart', 'Recommended'], Data: ['Sort', 'Filter'], 'PivotTable Analyze': ['Refresh', 'Field List'], Formulas: ['Insert Function', 'Name Manager'], Developer: ['Visual Basic', 'Macros'], View: ['Freeze Panes', 'Macros'], 'Power Pivot': ['Manage', 'Measures'], 'Power Query Editor': ['Close & Load', 'Refresh'] }[activeTab] || ['Refresh'];
    btnRow.replaceChildren(...[...new Set([...filler.slice(0, 2), ...buttons])].map((b) => h('span', { class: 'wt-btn' + (stp.button === b && stp.tab === activeTab ? ' hit' : '') }, b)));
    Object.values(areas).forEach((a) => a.querySelectorAll('.wt-chip').forEach((c) => c.remove()));
    Object.entries(fieldEls).forEach(([name, el2]) => el2.classList.toggle('on', [...placed].some((x) => x.startsWith(name + '|'))));
    for (const key of placed) { const [fld, area] = key.split('|'); const chip = h('span', { class: 'wt-chip' }, area === 'Values' ? `Sum of ${fld}` : fld); areas[area].append(chip); if (stp.pane && stp.pane.join('|') === key) anim(chip, [{ opacity: 0, transform: 'translate(-40px, -30px) scale(0.8)' }, { opacity: 1, transform: 'none' }], { spring: 'gesture' }); }
    overlay.innerHTML = '';
    const upTo = steps.slice(0, k + 1);
    const has = (area) => [...placed].some((x) => x.endsWith('|' + area));
    if (fields.length && has('Rows')) overlay.append(miniPivot(has('Values'), has('Columns'), upTo.some((x) => x.menu?.includes('%'))));
    if (upTo.some((x) => x.button?.includes('Slicer'))) {
      const sl = h('div', { class: 'wt-slicer' }, h('p', {}, 'Category'), ['Cookware', 'Linens', 'Storage', 'Tableware'].map((x, j) => h('span', { class: j === 1 ? 'on' : '' }, x)));
      overlay.append(sl); if (stp.button?.includes('Slicer')) anim(sl, [{ opacity: 0, transform: 'scale(0.9)' }, { opacity: 1, transform: 'none' }], { spring: 'playful' });
    }
    if (stp.menu) overlay.append(h('div', { class: 'wt-menu' }, ['Copy', 'Format Cells…', stp.menu, 'Field Settings…'].map((m) => h('span', { class: m === stp.menu ? 'hit' : '' }, m))));
    const chartOn = steps.slice(0, k + 1).some((x) => x.chart || x.menu?.includes('Combo') || x.menu?.includes('Secondary'));
    if (chartOn && !fields.length) overlay.insertAdjacentHTML('beforeend', comboSvg());
    if (steps.slice(0, k + 1).some((x) => x.spark)) overlay.insertAdjacentHTML('beforeend', sparkRows());
    if (stp.dialog) {
      const d = stp.dialog;
      const dlg = h('div', { class: 'wt-dialog' }, h('p', { class: 'wt-dlg-title' }, d.title),
        (d.fields || []).map(([lab, val]) => h('div', { class: 'wt-dlg-f' }, h('span', {}, lab), h('span', { class: 'wt-dlg-v' }, fill(val || '')))),
        d.list ? h('ol', { class: 'wt-dlg-list' }, d.list.map((x) => h('li', {}, fill(x)))) : null,
        h('div', { class: 'wt-dlg-btns' }, h('span', { class: 'hit' }, d.ok || 'OK'), h('span', {}, 'Cancel')));
      overlay.append(dlg); anim(dlg, [{ opacity: 0, transform: 'scale(0.96)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
    }
    if (stp.code) {
      const ed = h('div', { class: 'wt-code' }, h('p', { class: 'wt-dlg-title' }, stp.code.title || 'Module1 (Code)'), h('pre', {}, stp.code.lines.join('\n')));
      overlay.append(ed); anim(ed, [{ opacity: 0, transform: 'translateY(8px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
    }
    if (stp.button || stp.menu) { const hit = win.querySelector('.hit'); if (hit) anim(hit, [{ transform: 'scale(0.9)' }, { transform: 'scale(1.06)' }, { transform: 'scale(1)' }], { spring: 'playful' }); }
    say.textContent = stp.say;
    counter.textContent = t('step.of', { n: k + 1, total: steps.length });
    prev.disabled = k === 0; next.disabled = k === steps.length - 1;
  }
  function show(k) { if (k < 0 || k >= steps.length) return; i = k; render(k); }
  const el = h('div', { class: 'wt' }, win, h('div', { class: 'wt-bar' }, say, h('div', { class: 'wt-ctl' }, counter, prev, next)));
  return {
    el,
    play: () => {
      show(0);
      if (reduced()) return;
      // Auto-advance gently; any button press takes over.
      const tick = () => { if (i < steps.length - 1) { show(i + 1); timer = setTimeout(tick, 2600); } };
      timer = setTimeout(tick, 2600);
      [prev, next].forEach((b) => b.addEventListener('click', () => clearTimeout(timer), { once: true }));
    },
    stop: () => clearTimeout(timer),
  };
}

/* ================================================================== Practice: hub */
const localDay = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const addDays = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return localDay(d); };
const BOX_DAYS = [0, 1, 3, 7, 16, 35];
/** Flashcards come from the recap cards of finished lessons: the key formula, the shortcut and the classic mistake. */
function reviewCards() {
  const have = S.preview ? [...INDEX.keys()] : S.recaps.filter((id) => INDEX.has(id));
  return have.flatMap((id) => {
    const { lesson: l, L } = INDEX.get(id); const rc = l.recap; const where = `${t('learn.level', { n: L.level })} · ${l.title}`;
    const sc = rc.shortcut; const keys = os() === 'mac' ? sc.mac : sc.win;
    return [
      { id: `${id}:f`, where, front: l.hook.question, back: rc.formula, note: rc.formulaNote, code: true },
      { id: `${id}:k`, where, front: t('review.shortcutQ', { what: sc.what }), back: keys, code: true },
      { id: `${id}:m`, where, front: t('review.mistakeQ'), back: rc.mistake },
    ];
  });
}
const dueCards = () => { const today = localDay(); return reviewCards().filter((c) => !S.review[c.id] || S.review[c.id].due <= today); };

function screenPractice() {
  const due = dueCards().length; const total = reviewCards().length;
  const link = (href, ic, title, sub, extra) => h('a', { class: 'pr-card card', href }, h('span', { class: 'pr-icon', html: icon(ic) }), h('span', { class: 'pr-text' }, h('strong', {}, title), h('span', {}, sub)), extra || null, h('span', { class: 'pr-go', html: icon('arrow') }));
  const ivRows = INTERVIEW_SETS.map((set) => {
    const best = S.interview[set.id]?.best;
    return link(`#/practice/interview/${set.id}`, 'clock', set.title, t('practice.ivSub', { n: set.tasks.length, m: set.minutes }),
      best ? h('span', { class: 'chip' }, t('practice.best', { score: best.score, total: set.tasks.length, time: clockText(best.secs) })) : null);
  });
  const body = [
    h('section', { class: 'pr-group' }, h('h2', { class: 'h3' }, t('practice.review')),
      link('#/practice/review', 'flip', t('practice.reviewTitle'), total ? t('practice.reviewSub', { due, total }) : t('practice.reviewEmpty'),
        due ? h('span', { class: 'chip chip-accent' }, t('practice.due', { n: due })) : null)),
    h('section', { class: 'pr-group' }, h('h2', { class: 'h3' }, t('practice.interview')), h('p', { class: 'muted small' }, t('practice.interviewHelp')), ivRows),
    h('section', { class: 'pr-group' }, h('h2', { class: 'h3' }, t('practice.shortcuts')),
      link('#/practice/shortcuts', 'keyboard', t('practice.shortcutsTitle'), t('practice.shortcutsSub', { os: t('settings.keys.' + os()) }),
        S.shortcuts ? h('span', { class: 'chip' }, t('practice.best', { score: S.shortcuts.best, total: S.shortcuts.total, time: '' }).replace(/ · $/, '')) : null)),
    h('section', { class: 'pr-group' }, h('h2', { class: 'h3' }, t('practice.more')),
      link('#/cheatsheet', 'cards', t('learn.cheatsheet'), t('practice.cheatSub')),
      link('#/placement', 'compass', t('learn.placement'), t('practice.placeSub'))),
  ];
  const f = screenFrame({ title: t('practice.title'), sub: t('practice.sub'), body, cls: 'practice' });
  return { ...f, title: t('practice.title') };
}
const clockText = (secs) => `${Math.floor(secs / 60)}:${String(Math.floor(secs % 60)).padStart(2, '0')}`;
function subHeader(title, sub, ic) {
  return h('header', { class: 'player-bar' },
    h('a', { class: 'icon-btn', href: '#/practice', 'aria-label': t('nav.close'), html: icon('close') }),
    h('span', { class: 'player-badge', html: icon(ic) }),
    h('div', { class: 'player-titles' }, h('span', { class: 'player-title' }, title), h('span', { class: 'player-step' }, sub)));
}

/* ================================================================== Practice: spaced-repetition flashcards */
function screenReview() {
  const queue = dueCards().slice(0, 20);
  const total = queue.length; let doneCount = 0;
  const stage = h('div', { class: 'rv-stage' });
  const count = h('span', { class: 'player-step' });
  const header = subHeader(t('practice.reviewTitle'), '', 'flip'); header.querySelector('.player-step').replaceWith(count);
  const el = h('div', { class: 'player review-player' }, header, h('div', { class: 'stage' }, h('section', { class: 'step-view' }, stage)));
  let keyHandler = null;
  const finish = () => {
    const next = Object.values(S.review).map((x) => x.due).filter((d) => d > localDay()).sort()[0];
    count.textContent = t('review.count', { n: total, total });
    stage.replaceChildren(h('div', { class: 'rv-done' },
      h('h2', { class: 'display', tabindex: '-1' }, total ? t('review.doneTitle') : t('review.noneTitle')),
      h('p', { class: 'lede' }, total ? t('review.doneBody', { n: total }) : reviewCards().length ? t('review.noneBody') : t('practice.reviewEmpty')),
      next ? h('p', { class: 'muted' }, t('review.next', { date: fill(`{date:${next}}`) })) : null,
      h('a', { class: 'btn btn-primary btn-lg', href: '#/practice' }, t('btn.backToPractice'))));
    stage.querySelector('h2').focus({ preventScroll: true });
  };
  const showCard = () => {
    if (!queue.length) { finish(); return; }
    const c = queue[0];
    count.textContent = t('review.count', { n: Math.min(doneCount + 1, total), total });
    const face = (cls, ...kids) => h('div', { class: `rv-face ${cls}` }, h('p', { class: 'kicker' }, c.where), ...kids);
    const front = face('rv-front', h('p', { class: 'rv-q', html: md(fill(c.front)) }));
    const back = face('rv-back', h('p', { class: 'rv-q small muted', html: md(fill(c.front)) }), c.code ? h('code', { class: 'rv-a code' }, fill(c.back)) : h('p', { class: 'rv-a', html: md(fill(c.back)) }), c.note ? h('p', { class: 'muted small', html: md(fill(c.note)) }) : null);
    back.setAttribute('aria-hidden', 'true');
    const card = h('div', { class: 'rv-card' }, h('div', { class: 'rv-inner' }, front, back));
    const flipBtn = h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: () => flip() }, t('review.show'));
    const grades = h('div', { class: 'rv-grades', hidden: true, role: 'group', 'aria-label': t('review.howWell') },
      [['again', 0], ['good', 1], ['easy', 2]].map(([k, g]) => h('button', { type: 'button', class: 'btn' + (g === 1 ? ' btn-primary' : ''), onclick: () => rate(g) }, h('span', { class: 'kbd' }, String(g + 1)), t('review.' + k))));
    const live = h('p', { class: 'visually-hidden', 'aria-live': 'polite' });
    stage.replaceChildren(card, h('div', { class: 'rv-actions' }, flipBtn, grades), live);
    anim(card, [{ opacity: 0, transform: 'translateY(14px) scale(0.98)' }, { opacity: 1, transform: 'none' }], { spring: 'standard' });
    flipBtn.focus({ preventScroll: true });
    let flipped = false;
    function flip() {
      if (flipped) return; flipped = true;
      card.classList.add('is-flipped'); front.setAttribute('aria-hidden', 'true'); back.removeAttribute('aria-hidden');
      live.textContent = `${t('review.answer')}: ${back.querySelector('.rv-a').textContent}`;
      flipBtn.hidden = true; grades.hidden = false; grades.querySelectorAll('button')[1].focus({ preventScroll: true });
    }
    function rate(g) {
      if (!flipped) return;
      const st = S.review[c.id] || { box: 0 };
      if (g === 0) { st.box = 0; st.due = localDay(); queue.push(queue.shift()); } else {
        st.box = Math.min(BOX_DAYS.length - 1, st.box + g); st.due = addDays(BOX_DAYS[st.box]); queue.shift(); doneCount++;
      }
      S.review[c.id] = st; save();
      if (!reduced()) { const a = card.animate([{ opacity: 1, transform: 'none' }, { opacity: 0, transform: `translateX(${g === 0 ? -40 : 40}px)` }], { duration: 160, easing: 'ease-in', fill: 'forwards' }); a.finished.then(showCard); } else showCard();
    }
    keyHandler = (e) => {
      if (e.target.closest('input, textarea')) return;
      if (!flipped && (e.key === ' ' || e.key === 'Enter') && e.target === document.body) { e.preventDefault(); flip(); }
      else if (flipped && ['1', '2', '3'].includes(e.key)) { e.preventDefault(); rate(Number(e.key) - 1); }
    };
  };
  const onKey = (e) => keyHandler?.(e);
  document.addEventListener('keydown', onKey);
  if (!total) finish(); else showCard();
  return { el, title: t('practice.reviewTitle'), cleanup: () => document.removeEventListener('keydown', onKey) };
}

/* ================================================================== Practice: timed interview sets */
function screenInterview(id) {
  const set = INTERVIEW_SETS.find((x) => x.id === id);
  if (!set) { setTimeout(() => go('#/practice'), 0); return { el: h('div') }; }
  const rec = (S.interview[id] ||= {});
  const stage = h('div', { class: 'iv-stage' });
  const header = subHeader(set.title, t('practice.ivSub', { n: set.tasks.length, m: set.minutes }), 'clock');
  const clock = h('span', { class: 'iv-clock', role: 'timer', 'aria-live': 'off' });
  header.append(clock);
  const el = h('div', { class: 'player interview' }, header, h('div', { class: 'stage' }, h('section', { class: 'step-view' }, stage)));
  let tick = 0; let started = 0; let tv = null; let k = 0; const passed = [];
  const stopClock = () => clearInterval(tick);
  const intro = () => {
    clock.textContent = '';
    stage.replaceChildren(h('div', { class: 'iv-intro' },
      h('p', { class: 'kicker' }, t('practice.interview')), h('h2', { class: 'display', tabindex: '-1' }, set.title), h('p', { class: 'lede' }, set.blurb),
      h('ul', { class: 'iv-topics' }, set.tasks.map((x, i) => h('li', {}, h('span', { class: 'kbd' }, String(i + 1)), x.topic))),
      h('p', { class: 'muted' }, t('interview.rules', { m: set.minutes })),
      rec.best ? h('p', { class: 'chip' }, t('practice.best', { score: rec.best.score, total: set.tasks.length, time: clockText(rec.best.secs) })) : null,
      h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: start }, t('interview.start'))));
  };
  const updClock = () => {
    const secs = (Date.now() - started) / 1000;
    clock.textContent = `${clockText(secs)} / ${set.minutes}:00`;
    clock.classList.toggle('is-over', secs > set.minutes * 60);
  };
  function start() { k = 0; passed.length = 0; started = Date.now(); updClock(); tick = setInterval(updClock, 1000); showTask(); }
  function showTask() {
    tv?.destroy();
    const task = set.tasks[k]; const last = k === set.tasks.length - 1;
    const nextBtn = h('button', { type: 'button', class: 'btn btn-lg' + (passed[k] ? ' btn-primary' : ''), onclick: () => { if (last) results(); else { k++; showTask(); } } }, last ? t('interview.finish') : passed[k] ? t('interview.next') : t('interview.skip'));
    tv = taskView(task, {
      noHints: true, saved: { hints: 0 }, tools: { table: true },
      onPass: () => { passed[k] = true; nextBtn.className = 'btn btn-lg btn-primary'; nextBtn.textContent = last ? t('interview.finish') : t('interview.next'); nextBtn.focus({ preventScroll: true }); },
      passNote: () => t('interview.passNote'),
    });
    stage.replaceChildren(
      h('p', { class: 'kicker' }, `${t('interview.task', { n: k + 1, total: set.tasks.length })} · ${task.topic}`),
      tv.el, h('div', { class: 'iv-next' }, nextBtn));
    anim(stage, [{ opacity: 0, transform: 'translateX(24px)' }, { opacity: 1, transform: 'none' }], { spring: 'standard' });
    stage.querySelector('.task-prompt p')?.setAttribute('tabindex', '-1');
    stage.querySelector('.task-prompt p')?.focus({ preventScroll: true });
  }
  function results() {
    stopClock(); tv?.destroy(); tv = null;
    const secs = Math.round((Date.now() - started) / 1000); const score = passed.filter(Boolean).length;
    const better = !rec.best || score > rec.best.score || (score === rec.best.score && secs < rec.best.secs);
    rec.last = { score, secs, at: localDay() }; if (better) rec.best = { score, secs }; save();
    clock.textContent = clockText(secs);
    stage.replaceChildren(h('div', { class: 'iv-result' },
      h('p', { class: 'kicker' }, t('interview.result')),
      h('h2', { class: 'display', tabindex: '-1' }, t('interview.score', { score, total: set.tasks.length })),
      h('p', { class: 'lede' }, t(secs <= set.minutes * 60 ? 'interview.inTime' : 'interview.overTime', { time: clockText(secs), m: set.minutes })),
      better && rec.last ? h('p', { class: 'chip chip-accent' }, t('interview.newBest')) : h('p', { class: 'chip' }, t('practice.best', { score: rec.best.score, total: set.tasks.length, time: clockText(rec.best.secs) })),
      h('ul', { class: 'iv-list' }, set.tasks.map((x, i) => h('li', { class: passed[i] ? 'ok' : 'miss' }, h('span', { html: icon(passed[i] ? 'check' : 'close') }), x.topic))),
      h('div', { class: 'iv-actions' }, h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: start }, t('interview.again')), h('a', { class: 'btn btn-lg', href: '#/practice' }, t('btn.backToPractice')))));
    stage.querySelector('h2').focus({ preventScroll: true });
    if (score === set.tasks.length) anim(stage.querySelector('h2'), [{ transform: 'scale(0.9)' }, { transform: 'none' }], { spring: 'playful' });
  }
  intro();
  return { el, title: set.title, cleanup: () => { stopClock(); tv?.destroy(); } };
}

/* ================================================================== Practice: shortcut trainer */
const MOD_KEY = { Ctrl: 'ctrlKey', Cmd: 'metaKey', Alt: 'altKey', Option: 'altKey', Shift: 'shiftKey' };
const comboText = ([mods, key]) => [...mods, key].join('+');
function screenShortcuts() {
  const sys = os();
  const list = SHORTCUTS.map((x) => ({ ...x, keys: x[sys], reserved: !!x.reserved?.[sys] }));
  // Phones and tablets usually have no keyboard: every shortcut is picked on screen there.
  const touchOnly = matchMedia('(hover: none) and (pointer: coarse)').matches;
  const stage = h('div', { class: 'kc-stage' });
  const header = subHeader(t('practice.shortcutsTitle'), t('shortcuts.showing', { os: t('settings.keys.' + sys) }), 'keyboard');
  const el = h('div', { class: 'player shortcuts' }, header, h('div', { class: 'stage' }, h('section', { class: 'step-view' }, stage)));
  let timer = 0;
  const intro = () => {
    stage.replaceChildren(h('div', { class: 'kc-intro' },
      h('h2', { class: 'display', tabindex: '-1' }, t('practice.shortcutsTitle')), h('p', { class: 'lede' }, t('shortcuts.intro')),
      h('p', { class: 'muted' }, t('shortcuts.osNote', { os: t('settings.keys.' + sys) }), ' ', h('a', { href: '#/settings' }, t('settings.title'))),
      h('div', { class: 'iv-actions' }, h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: drill }, t('shortcuts.start'))),
      h('h3', { class: 'h3' }, t('shortcuts.all')),
      h('table', { class: 'kc-table' }, h('tbody', {}, list.map((x) => h('tr', {}, h('td', {}, x.what), h('td', {}, h('kbd', {}, comboText(x.keys))), h('td', { class: 'muted small' }, x.reserved ? t('shortcuts.reservedNote') : '')))))));
  };
  function drill() {
    const deck = [...list].sort(() => Math.random() - 0.5).slice(0, 10);
    let i = 0; let score = 0;
    const next = () => {
      clearTimeout(timer);
      if (i >= deck.length) return done();
      const x = deck[i]; let missed = false; let finished = false;
      const fb = h('p', { class: 'kc-fb', role: 'status' });
      const reveal = h('button', { type: 'button', class: 'btn btn-ghost', onclick: () => { missed = true; fb.className = 'kc-fb'; fb.replaceChildren(t('shortcuts.answer'), ' ', h('kbd', {}, comboText(x.keys))); showNext(); } }, t('shortcuts.show'));
      const nextBtn = h('button', { type: 'button', class: 'btn btn-primary', hidden: true, onclick: () => { i++; next(); } }, t('interview.next'));
      const showNext = () => { finished = true; reveal.hidden = true; nextBtn.hidden = false; nextBtn.focus({ preventScroll: true }); };
      const right = () => {
        if (finished) return; finished = true;
        if (!missed) score++;
        fb.className = 'kc-fb ok'; fb.replaceChildren(h('span', { html: icon('check') }), ' ', t('shortcuts.right'), ' ', h('kbd', {}, comboText(x.keys)));
        anim(fb, [{ transform: 'scale(0.96)' }, { transform: 'none' }], { spring: 'playful' });
        reveal.hidden = true; timer = setTimeout(() => { i++; next(); }, reduced() ? 1200 : 800);
      };
      const wrong = (label) => { missed = true; fb.className = 'kc-fb bad'; fb.replaceChildren(t('shortcuts.wrong', { got: label })); anim(fb, [{ transform: 'translateX(-4px)' }, { transform: 'translateX(4px)' }, { transform: 'none' }], { ms: 220, easing: 'linear' }); };
      let input;
      if (!x.reserved && !touchOnly) {
        input = h('div', { class: 'kc-pad', tabindex: '0', role: 'textbox', 'aria-label': t('shortcuts.padLabel', { what: x.what }) }, h('span', { html: icon('keyboard') }), t('shortcuts.press'));
        input.addEventListener('keydown', (e) => {
          if (['Shift', 'Control', 'Alt', 'Meta', 'CapsLock'].includes(e.key)) return;
          if ((e.key === 'Tab' || e.key === 'Escape') && !e.ctrlKey && !e.metaKey && !e.altKey) return;
          e.preventDefault(); e.stopPropagation();
          if (finished) return;
          const [mods, , code] = x.keys;
          const want = { ctrlKey: false, metaKey: false, altKey: false, shiftKey: false }; mods.forEach((m) => { want[MOD_KEY[m]] = true; });
          const ok = code === e.code && Object.keys(want).every((m) => want[m] === e[m]);
          const pressed = [e.ctrlKey && 'Ctrl', e.metaKey && (sys === 'mac' ? 'Cmd' : 'Win'), e.altKey && (sys === 'mac' ? 'Option' : 'Alt'), e.shiftKey && 'Shift'].filter(Boolean);
          const keyName = e.code.replace(/^Key|^Digit/, '').replace(/^Arrow(\w+)/, (_, d) => ({ Down: '↓', Up: '↑', Left: '←', Right: '→' }[d]));
          if (ok) right(); else wrong([...pressed, keyName].join('+'));
        });
      } else {
        const [mods, key] = x.keys;
        const modNames = sys === 'mac' ? ['Cmd', 'Ctrl', 'Option', 'Shift'] : ['Ctrl', 'Alt', 'Shift'];
        const chosen = new Set(); let pick = null;
        const modBtns = modNames.map((m) => h('button', { type: 'button', class: 'kc-key mod', 'aria-pressed': 'false', onclick: (e) => { const b = e.currentTarget; if (chosen.has(m)) chosen.delete(m); else chosen.add(m); b.setAttribute('aria-pressed', String(chosen.has(m))); } }, m));
        const keys = [key, ...PICK_KEYS.filter((k2) => k2 !== key).sort(() => Math.random() - 0.5).slice(0, 5)].sort();
        const keyBtns = keys.map((k2) => h('button', { type: 'button', class: 'kc-key', 'aria-pressed': 'false', onclick: (e) => { pick = k2; keyBtns.forEach((b) => b.setAttribute('aria-pressed', String(b === e.currentTarget))); } }, k2));
        const check = h('button', { type: 'button', class: 'btn btn-primary', onclick: () => {
          if (finished) return;
          const ok = pick === key && chosen.size === mods.length && mods.every((m) => chosen.has(m));
          if (ok) right(); else wrong([...chosen, pick || '?'].join('+'));
        } }, t('btn.check'));
        input = h('div', { class: 'kc-pick' }, h('p', { class: 'muted small' }, t(x.reserved ? 'shortcuts.reserved' : 'shortcuts.pickTouch')),
          h('div', { class: 'kc-row', role: 'group', 'aria-label': t('shortcuts.mods') }, modBtns), h('div', { class: 'kc-row', role: 'group', 'aria-label': t('shortcuts.keys') }, keyBtns), check);
      }
      stage.replaceChildren(h('div', { class: 'kc-drill' },
        h('p', { class: 'kicker' }, t('shortcuts.progress', { n: i + 1, total: deck.length })),
        h('h2', { class: 'h1', tabindex: '-1' }, x.what), input, fb, h('div', { class: 'kc-actions' }, reveal, nextBtn)));
      anim(stage.firstChild, [{ opacity: 0, transform: 'translateX(20px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
      (x.reserved || touchOnly ? stage.querySelector('h2') : input).focus({ preventScroll: true });
    };
    const done = () => {
      const better = !S.shortcuts || score > S.shortcuts.best;
      if (better) S.shortcuts = { best: score, total: deck.length, at: localDay() }; save();
      stage.replaceChildren(h('div', { class: 'kc-done' },
        h('p', { class: 'kicker' }, t('practice.shortcutsTitle')), h('h2', { class: 'display', tabindex: '-1' }, t('shortcuts.score', { score, total: deck.length })),
        h('p', { class: 'lede' }, better ? t('interview.newBest') : t('shortcuts.keepGoing')),
        h('div', { class: 'iv-actions' }, h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: drill }, t('interview.again')), h('a', { class: 'btn btn-lg', href: '#/practice' }, t('btn.backToPractice')))));
      stage.querySelector('h2').focus({ preventScroll: true });
    };
    next();
  }
  intro();
  return { el, title: t('practice.shortcutsTitle'), cleanup: () => clearTimeout(timer) };
}

/* ================================================================== Export and import progress */
function exportProgress() {
  const data = { app: 'sheetwise', exported: new Date().toISOString(), state: S };
  const bytes = new TextEncoder().encode(JSON.stringify(data, null, 1));
  download(bytes, `sheetwise-progress-${localDay()}.json`, 'application/json');
  toast(t('settings.exported'));
}
function importProgress(file, after) {
  const fr = new FileReader();
  fr.onload = () => {
    try {
      const data = JSON.parse(fr.result);
      const st = data?.state;
      if (data?.app !== 'sheetwise' || !st || st.v !== 1 || typeof st.lessons !== 'object') throw new Error('shape');
      const keep = { region: S.region, theme: S.theme, motion: S.motion, keys: S.keys };
      for (const k of Object.keys(S)) delete S[k];
      Object.assign(S, structuredClone(DEFAULTS), st, { region: st.region || keep.region });
      save(); applySettings(); toast(t('settings.imported')); after?.();
    } catch { toast(t('settings.importBad')); }
  };
  fr.readAsText(file);
}

/* ================================================================== Placement test */
function screenPlacement() {
  const qs = REAL.flatMap((L) => (L.placement || []).map((q) => ({ ...q, level: L.level })));
  const answers = [];
  const stage = h('div', { class: 'place-stage' });
  const bar = h('div', { class: 'place-bar', 'aria-hidden': 'true' }, qs.map(() => h('span')));
  const header = h('header', { class: 'player-bar' },
    h('a', { class: 'icon-btn', href: '#/learn', 'aria-label': t('nav.close'), html: icon('close') }),
    h('span', { class: 'player-badge', html: icon('compass') }),
    h('div', { class: 'player-titles' }, h('span', { class: 'player-title' }, t('place.title')), h('span', { class: 'player-step' }, t('place.sub'))));
  const el = h('div', { class: 'player placement' }, header, h('div', { class: 'stage' }, h('section', { class: 'step-view' }, bar, stage)));
  const swap = (node, dir = 1) => { stage.replaceChildren(node); anim(node, [{ opacity: 0, transform: `translateX(${dir * 28}px)` }, { opacity: 1, transform: 'none' }], { spring: 'standard' }); const hd = node.querySelector('h2'); if (hd) { hd.setAttribute('tabindex', '-1'); hd.focus({ preventScroll: true }); } };
  const intro = () => {
    const prevRes = S.placement;
    return h('div', { class: 'place-intro' },
      h('h2', { class: 'display' }, t('place.title')), h('p', { class: 'lede' }, t('place.sub')),
      prevRes ? h('p', { class: 'chip' }, t('learn.placed', { n: prevRes.level })) : null,
      h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: () => ask(0) }, prevRes ? t('place.retake') : t('place.start')));
  };
  const ask = (k) => {
    [...bar.children].forEach((b, j) => { b.className = j < k ? 'done' : j === k ? 'now' : ''; });
    if (k >= qs.length) { result(); return; }
    const q = qs[k];
    const pick = (i) => { answers[k] = i; ask(k + 1); };
    swap(h('div', { class: 'place-q' },
      h('p', { class: 'kicker' }, `${t('place.q', { n: k + 1, total: qs.length })} · ${t('learn.level', { n: q.level })}`),
      h('h2', { class: 'h2', html: md(fill(q.q)) }),
      h('div', { class: 'q-opts', role: 'group' }, q.options.map((o, i) => h('button', { type: 'button', class: 'q-opt', onclick: () => pick(i) }, h('span', { class: 'q-letter' }, 'ABCD'[i]), h('span', { html: md(fill(o)) })))),
      h('button', { type: 'button', class: 'btn btn-ghost', onclick: () => pick(-1) }, t('place.dontKnow'))));
  };
  const result = () => {
    const per = REAL.map((L) => { const mine = qs.map((q, i) => ({ q, i })).filter((x) => x.q.level === L.level); return { level: L.level, right: mine.filter((x) => answers[x.i] === x.q.answer).length, total: mine.length }; });
    const firstGap = per.find((x) => x.right < Math.ceil(x.total * 0.66));
    const level = Math.max(firstGap ? firstGap.level : REAL.length + 1, S.placement?.level || 1);
    const score = per.reduce((a, x) => a + x.right, 0);
    S.placement = { level, score, at: new Date().toISOString().slice(0, 10) }; save();
    const top = level > REAL.length;
    const storyN = Math.min(level - 1, CHAPTERS.filter((c) => c.scenes).length);
    swap(h('div', { class: 'place-result' },
      h('p', { class: 'kicker' }, t('place.title')),
      h('h2', { class: 'display' }, top ? t('place.resultTop') : t('place.result', { n: level })),
      h('p', { class: 'lede' }, top ? t('place.resultTopBody', { score }) : t('place.resultBody', { score, n: level, story: storyN ? t('place.story', { n: storyN }) : '' })),
      h('ul', { class: 'place-scores' }, per.map((x) => h('li', {}, h('span', {}, t('place.levelScore', { n: x.level, right: x.right, total: x.total })), h('span', { class: 'meter-bar' }, h('span', { style: { transform: `scaleX(${x.right / x.total})` } }))))),
      h('p', { class: 'muted small' }, t('place.note')),
      h('a', { class: 'btn btn-primary btn-lg', href: '#/learn' }, top ? t('learn.title') : t('place.go', { n: level }))));
  };
  stage.append(intro());
  return { el, title: t('place.title') };
}

/* ================================================================== Cheat sheet */
function screenCheatSheet() {
  const q = h('input', { class: 'text-in', type: 'search', placeholder: t('cheat.search'), 'aria-label': t('cheat.search') });
  const printBtn = h('button', { type: 'button', class: 'btn', onclick: () => print(), html: icon('print') + ' ' + esc(t('cheat.print')) });
  const none = h('p', { class: 'muted', hidden: true });
  const have = new Set(S.preview ? [...INDEX.keys()] : S.recaps);
  const sections = REAL.map((L) => {
    const got = L.lessons.filter((l) => have.has(l.id));
    if (!got.length) return null;
    const cards = got.map((l) => {
      const sc = l.recap.shortcut; const k2 = os() === 'mac' ? sc.mac : sc.win;
      const card = h('article', { class: 'cheat-card' },
        h('p', { class: 'cheat-id' }, h('span', { class: 'cheat-badge' }, l.id), l.title),
        h('code', { class: 'rc-formula' }, fill(l.recap.formula)), h('p', { class: 'muted small' }, fill(l.recap.formulaNote)),
        h('p', { class: 'rc-keys' }, k2.split('+').map((x, i) => [i ? h('span', { class: 'plus' }, '+') : null, h('kbd', {}, x)]), h('span', { class: 'muted small' }, ' ' + sc.what)),
        h('p', { class: 'cheat-mistake' }, h('strong', {}, t('recap.mistake') + ': '), fill(l.recap.mistake)));
      card.dataset.text = card.textContent.toLowerCase();
      return card;
    });
    const left = L.lessons.length - got.length;
    return h('section', { class: 'cheat-level' }, h('h2', { class: 'h3' }, `${t('learn.level', { n: L.level })} · ${L.title}`), h('div', { class: 'cheat-grid' }, cards), left ? h('p', { class: 'muted small no-print' }, t('cheat.locked', { n: left })) : null);
  }).filter(Boolean);
  q.addEventListener('input', () => {
    const v = q.value.trim().toLowerCase(); let shown = 0;
    sections.forEach((sec) => { let any = 0; sec.querySelectorAll('.cheat-card').forEach((c) => { const on = !v || c.dataset.text.includes(v); c.hidden = !on; any += on; }); sec.hidden = !any; shown += any; });
    none.hidden = shown > 0 || !v; none.textContent = t('cheat.noMatch', { q: q.value.trim() });
  });
  const body = sections.length ? [h('div', { class: 'cheat-tools no-print' }, q, printBtn), none, ...sections] : [h('p', { class: 'muted' }, t('cheat.empty')), h('a', { class: 'btn btn-primary', href: '#/learn' }, t('learn.title'))];
  const f = screenFrame({ title: t('cheat.title'), sub: t('cheat.sub'), body, cls: 'cheatsheet', vtTarget: 'cheatsheet' });
  return { ...f, title: t('cheat.title') };
}

/* ================================================================== Settings */
function segmented(label, key, options, onChange) {
  return h('div', { class: 'field' }, h('span', { class: 'field-label', id: `lbl-${key}` }, label),
    h('div', { class: 'seg-ctl', role: 'radiogroup', 'aria-labelledby': `lbl-${key}` }, options.map(([v, txt]) => h('label', { class: 'seg-opt' },
      h('input', { type: 'radio', name: key, value: v, checked: S[key] === v, onchange: () => { S[key] = v; save(); applySettings(); onChange?.(); } }), h('span', {}, txt)))));
}
function screenSettings() {
  let armed = false;
  const resetBtn = h('button', { type: 'button', class: 'btn btn-danger', onclick: () => {
    if (!armed) { armed = true; resetBtn.textContent = t('settings.resetConfirm'); return; }
    const keep = { region: S.region, theme: S.theme, motion: S.motion, keys: S.keys };
    for (const k of Object.keys(S)) delete S[k];
    Object.assign(S, structuredClone(DEFAULTS), keep); save(); toast(t('settings.resetDone'));
    armed = false; resetBtn.textContent = t('settings.reset');
  } }, t('settings.reset'));
  const nameIn = h('input', { class: 'text-in', value: S.name, maxlength: '30', autocomplete: 'given-name', onchange: () => { S.name = nameIn.value.trim(); save(); } });
  const body = [
    h('section', { class: 'card settings-card' },
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, t('settings.region')), regionCards('settings-region', (id) => { S.region = id; save(); toast(`${t('settings.region')}: ${REGIONS[id].label}`); }), h('p', { class: 'help' }, t('settings.regionHelp'))),
      segmented(t('settings.theme'), 'theme', [['system', t('settings.theme.system')], ['light', t('settings.theme.light')], ['dark', t('settings.theme.dark')], ['sepia', t('settings.theme.sepia')], ['contrast', t('settings.theme.contrast')]]),
      segmented(t('settings.motion'), 'motion', [['system', t('settings.motion.system')], ['full', t('settings.motion.full')], ['reduced', t('settings.motion.reduced')]]),
      segmented(t('settings.keys'), 'keys', [['auto', t('settings.keys.auto')], ['win', t('settings.keys.win')], ['mac', t('settings.keys.mac')]]),
      h('label', { class: 'field' }, h('span', { class: 'field-label' }, t('settings.name')), nameIn),
      h('label', { class: 'field toggle-field' }, h('span', {}, h('span', { class: 'field-label' }, t('settings.preview')), h('span', { class: 'help' }, t('settings.previewHelp'))),
        h('input', { type: 'checkbox', class: 'toggle', role: 'switch', checked: S.preview, onchange: (e) => { S.preview = e.target.checked; save(); } }))),
    h('section', { class: 'card settings-card' }, h('h2', { class: 'h3' }, t('settings.progress')), h('p', { class: 'help' }, t('settings.progressHelp')),
      h('div', { class: 'settings-row' },
        h('button', { type: 'button', class: 'btn', onclick: exportProgress, html: icon('download') + ' ' + esc(t('settings.export')) }),
        h('label', { class: 'btn file-btn' }, h('span', { html: icon('upload') }), t('settings.import'),
          h('input', { type: 'file', accept: '.json,application/json', class: 'visually-hidden', onchange: (e) => { const file = e.target.files[0]; e.target.value = ''; if (file) importProgress(file, () => go('#/')); } })))),
    h('section', { class: 'card settings-card' }, h('h2', { class: 'h3' }, t('settings.about')), h('p', {}, t('settings.aboutBody', { app: APP_NAME })), h('p', {}, h('a', { href: 'tests.html' }, t('settings.tests'))), resetBtn),
  ];
  const f = screenFrame({ title: t('settings.title'), body, cls: 'settings' });
  return { ...f, title: t('settings.title') };
}

/* ================================================================== Concept diagrams */
function diagram(kind) {
  const spec = typeof kind === 'object' ? kind : null;
  const make = DIAGRAMS[spec ? spec.type : kind] || (() => ({ el: h('div') }));
  const d = make(spec);
  const replay = d.play ? h('button', { type: 'button', class: 'btn btn-sm dg-replay', html: icon('play') + ' ' + esc(t('btn.replay')) }) : null;
  let timers = [];
  const wait = (ms) => new Promise((res) => timers.push(setTimeout(res, reduced() ? 0 : ms)));
  const stop = () => { timers.forEach(clearTimeout); timers = []; };
  const play = async () => { if (!d.play) return; stop(); d.reset?.(); await d.play(wait); };
  if (replay) replay.onclick = play;
  const el = h('figure', { class: 'diagram' }, d.el, replay);
  return { el, play: () => { if (!reduced()) play(); else d.final?.(); }, stop };
}
const DIAGRAMS = {
  'cells-dates': () => {
    const cols = 'ABCDE'; const rows = 6;
    const cells = [];
    const grid = h('div', { class: 'dg-grid', style: { '--cols': cols.length } }, h('span', { class: 'dg-h' }), [...cols].map((c) => h('span', { class: 'dg-h' }, c)),
      Array.from({ length: rows }, (_, r) => [h('span', { class: 'dg-h' }, String(r + 1)), [...cols].map((c, j) => { const s = h('span', { class: 'dg-c' }); cells.push({ s, r, j }); return s; })]));
    const label = h('div', { class: 'dg-label' });
    const dateCard = h('div', { class: 'dg-date' }, h('span', { class: 'dg-date-a' }, fill('{date:2026-01-01}')), h('span', { class: 'dg-arrow' }, '='), h('span', { class: 'dg-date-b' }, fill('{num:46023}')));
    const set = (fn) => cells.forEach((x) => { x.s.className = 'dg-c ' + (fn(x) || ''); });
    return {
      el: h('div', { class: 'dg dg-cells' }, grid, label, dateCard),
      reset: () => { set(() => ''); label.textContent = ''; dateCard.classList.remove('flip'); },
      final: () => { set((x) => (x.r <= 2 && x.j <= 2 ? 'rng' : '')); label.textContent = 'A1:C3 · 9 cells'; dateCard.classList.add('flip'); },
      play: async (wait) => {
        set((x) => (x.j === 2 ? 'col' : '')); label.textContent = 'Column C'; await wait(900);
        set((x) => (x.j === 2 ? 'col' : '') + (x.r === 4 ? ' row' : '')); label.textContent = 'Row 5'; await wait(900);
        set((x) => (x.j === 2 && x.r === 4 ? 'hit' : '')); label.textContent = 'Cell C5'; await wait(1200);
        set((x) => (x.r <= 2 && x.j <= 2 ? 'rng' : '')); label.textContent = 'A1:C3 · 9 cells'; await wait(1300);
        dateCard.classList.add('flip');
      },
    };
  },
  precedence: () => {
    const states = [['=2+', ['3*4', 'hl'], ''], ['=2+', ['12', 'just'], ''], [['=14', 'just']]];
    const line = h('div', { class: 'dg-formula' });
    const rungs = ['( )', '^', '* /', '+ −'].map((x) => h('li', {}, x));
    const render = (i) => { line.innerHTML = states[i].map((p) => (Array.isArray(p) ? `<span class="${p[1]}">${esc(p[0])}</span>` : esc(p))).join(''); };
    const light = (k) => rungs.forEach((r, i) => r.classList.toggle('on', i === k));
    return {
      el: h('div', { class: 'dg dg-prec' }, line, h('ol', { class: 'dg-ladder', 'aria-label': 'Order of operations' }, rungs)),
      reset: () => { render(0); light(-1); }, final: () => { render(2); light(3); },
      play: async (wait) => { render(0); await wait(500); light(2); await wait(1100); render(1); await wait(900); light(3); await wait(800); render(2); },
    };
  },
  'function-funnel': () => {
    const vals = [10, 'n/a', 20, '', 30];
    const col = h('div', { class: 'dg-col' }, vals.map((v) => h('span', { class: 'dg-c' + (typeof v === 'number' ? ' n' : v ? ' t' : '') }, String(v))));
    const res = (name, v) => h('div', { class: 'dg-res' }, h('code', {}, `=${name}(B2:B6)`), h('strong', {}, String(v)));
    const outs = [res('SUM', 60), res('COUNT', 3), res('COUNTA', 4)];
    return {
      el: h('div', { class: 'dg dg-funnel' }, col, h('div', { class: 'dg-outs' }, outs)),
      reset: () => outs.forEach((o) => o.classList.remove('on')), final: () => outs.forEach((o) => o.classList.add('on')),
      play: async (wait) => { for (const o of outs) { await wait(700); o.classList.add('on'); anim(o, [{ opacity: 0, transform: 'translateX(-12px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' }); } },
    };
  },
  'ref-playground': () => {
    const modes = ['A1', '$A$1', 'A$1', '$A1'];
    let mode = 0;
    const size = 4; const cellPx = 64;
    const svgNS = 'http://www.w3.org/2000/svg';
    const wrap = h('div', { class: 'dg-play' });
    const btns = modes.map((m, i) => h('button', { type: 'button', class: 'dg-mode', 'aria-pressed': String(i === 0), onclick: () => setMode(i) }, m));
    const f4 = h('button', { type: 'button', class: 'btn btn-sm', onclick: () => setMode((mode + 1) % 4) }, h('kbd', {}, 'F4'), ' cycle');
    const caption = h('p', { class: 'dg-cap', 'aria-live': 'polite' });
    const board = h('div', { class: 'dg-board', style: { '--n': size } });
    const svg = document.createElementNS(svgNS, 'svg'); svg.setAttribute('class', 'dg-lines'); svg.setAttribute('aria-hidden', 'true');
    const caps = { 0: 'Relative: every copy points one up and one left of itself.', 1: 'Absolute: every copy points at A1.', 2: 'Row pinned: copies stay in row 1, columns move.', 3: 'Column pinned: copies stay in column A, rows move.' };
    const draw = () => {
      const colAbs = mode === 1 || mode === 3; const rowAbs = mode === 1 || mode === 2;
      board.replaceChildren(); svg.replaceChildren();
      const targets = new Map();
      for (let r = 0; r < size; r++) for (let c = 0; c < size; c++) {
        const isCopy = r >= 1 && c >= 1;
        let txt = '';
        if (isCopy) {
          const tr = rowAbs ? 0 : r - 1; const tc = colAbs ? 0 : c - 1;
          txt = `=${colAbs ? '$' : ''}${'ABCD'[tc]}${rowAbs ? '$' : ''}${tr + 1}`;
          const k = `${tr},${tc}`; targets.set(k, (targets.get(k) || 0) + 1);
          const line = document.createElementNS(svgNS, 'line');
          line.setAttribute('x1', c * cellPx + cellPx / 2); line.setAttribute('y1', r * cellPx + cellPx / 2);
          line.setAttribute('x2', tc * cellPx + cellPx / 2); line.setAttribute('y2', tr * cellPx + cellPx / 2);
          line.setAttribute('class', r === 1 && c === 1 ? 'src' : '');
          line.setAttribute('pathLength', '1');
          svg.append(line);
        }
        board.append(h('span', { class: 'dg-pc' + (isCopy ? ' copy' : '') + (r === 1 && c === 1 ? ' src' : '') }, h('span', { class: 'dg-addr' }, `${'ABCD'[c]}${r + 1}`), txt));
      }
      for (const [k, n] of targets) { const [r, c] = k.split(',').map(Number); board.children[r * size + c].classList.add('target'); board.children[r * size + c].dataset.n = n; }
      board.prepend(svg);
      caption.textContent = caps[mode];
      btns.forEach((b, i) => b.setAttribute('aria-pressed', String(i === mode)));
      if (!reduced()) [...svg.children].forEach((l, i) => l.animate([{ strokeDashoffset: 1 }, { strokeDashoffset: 0 }], { duration: 380, delay: i * 25, easing: 'cubic-bezier(0.05,0.7,0.1,1)', fill: 'backwards' }));
    };
    const setMode = (i) => { mode = i; draw(); };
    svg.setAttribute('viewBox', `0 0 ${size * cellPx} ${size * cellPx}`);
    wrap.append(h('p', { class: 'dg-cap small' }, 'B2 holds =A1. It is copied across and down to D4.'), h('div', { class: 'dg-modes', role: 'group', 'aria-label': 'Reference type' }, btns, f4), board, caption);
    draw();
    return { el: h('div', { class: 'dg' }, wrap) };
  },
  'format-lens': () => {
    const views = [
      ['Currency', () => Object.values(REGIONS).map((Rg) => [Rg.short, E.formatValue(1234567.891, { type: 'currency' }, Rg)]), '1234567.891'],
      ['Percent', () => [['0 decimals', E.formatValue(0.125, { type: 'percent' }, R())], ['1 decimal', E.formatValue(0.125, { type: 'percent', decimals: 1 }, R())]], '0.125'],
      ['Date', () => Object.values(REGIONS).map((Rg) => [Rg.short, E.formatDate(46023, Rg)]), '46023'],
    ];
    let k = 0;
    const raw = h('code', { class: 'dg-raw' });
    const out = h('div', { class: 'dg-lens-out' });
    const tabs = views.map((v, i) => h('button', { type: 'button', class: 'dg-mode', 'aria-pressed': String(i === 0), onclick: () => show(i) }, v[0]));
    const show = (i) => {
      k = i; tabs.forEach((b, j) => b.setAttribute('aria-pressed', String(j === i)));
      raw.textContent = views[i][2];
      out.replaceChildren(...views[i][1]().map(([lab, val], j) => { const row = h('div', { class: 'dg-lens-row' }, h('span', { class: 'muted' }, lab), h('strong', {}, val)); anim(row, [{ opacity: 0, transform: 'translateY(6px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy', delay: j * 40 }); return row; }));
    };
    show(0);
    return { el: h('div', { class: 'dg dg-lens' }, h('div', { class: 'dg-modes' }, tabs), h('div', { class: 'dg-lens-bar' }, h('span', { class: 'muted' }, 'Value underneath'), raw), out) };
  },
  'sort-filter': () => {
    const data = [['Brambleton', 6, '{city:0}'], ['Larkspur', 21, '{city:1}'], ['Quillfield', 12, '{city:0}'], ['Tidewick', 7, '{city:4}'], ['Fennimore', 11, '{city:5}']].map((r) => [r[0], r[1], fill(r[2])]);
    let rows = data.slice(); let filtered = false;
    const table = h('div', { class: 'dg-table' });
    const draw = (animate) => {
      const first = new Map([...table.children].map((el) => [el.dataset.k, el.getBoundingClientRect().top]));
      table.replaceChildren(h('div', { class: 'dg-tr head' }, h('span', {}, 'Supplier'), h('span', {}, 'Lead time'), h('span', {}, 'City')),
        ...rows.map((r) => h('div', { class: 'dg-tr' + (filtered && r[2] !== data[0][2] ? ' out' : ''), 'data-k': r[0] }, h('span', {}, r[0]), h('span', { class: 'n' }, String(r[1])), h('span', {}, r[2]))));
      if (animate && !reduced()) [...table.children].forEach((el) => { const y0 = first.get(el.dataset.k); if (y0 === undefined) return; const dy = y0 - el.getBoundingClientRect().top; if (dy) el.animate([{ transform: `translateY(${dy}px)` }, { transform: 'none' }], { duration: SPRINGS.standard.ms, easing: SPRINGS.standard.easing }); });
    };
    const b1 = h('button', { type: 'button', class: 'btn btn-sm', onclick: () => { rows = rows.slice().sort((a, b) => b[1] - a[1]); draw(true); } }, 'Sort: lead time ↓');
    const b2 = h('button', { type: 'button', class: 'btn btn-sm', onclick: () => { filtered = !filtered; draw(true); } }, `Filter: ${data[0][2]}`);
    const b3 = h('button', { type: 'button', class: 'btn btn-sm btn-ghost', onclick: () => { rows = data.slice(); filtered = false; draw(true); } }, 'Reset');
    draw(false);
    return { el: h('div', { class: 'dg dg-sf' }, h('div', { class: 'dg-modes' }, b1, b2, b3), table) };
  },
  'chart-chooser': () => {
    const choices = [
      ['Compare categories', 'column', 'Column or bar'], ['Trend over time', 'line', 'Line'], ['Parts of a whole (≤ 5)', 'pie', 'Pie'], ['12 parts? Changes over time?', 'nopie', 'Not a pie'],
    ];
    const art = {
      column: '<rect x="10" y="40" width="14" height="30"/><rect x="30" y="22" width="14" height="48"/><rect x="50" y="32" width="14" height="38"/><rect x="70" y="12" width="14" height="58"/>',
      line: '<polyline points="8,60 28,48 48,52 68,30 88,14" fill="none" stroke-width="4"/>',
      pie: '<circle cx="48" cy="40" r="30"/><path d="M48 40 L48 10 A30 30 0 0 1 76 50 Z" class="alt"/><path d="M48 40 L76 50 A30 30 0 0 1 30 64 Z" class="alt2"/>',
      nopie: '<circle cx="48" cy="40" r="30"/>' + Array.from({ length: 12 }, (_, i) => `<line x1="48" y1="40" x2="${48 + 30 * Math.cos((i * Math.PI) / 6)}" y2="${40 + 30 * Math.sin((i * Math.PI) / 6)}" class="cut"/>`).join('') + '<line x1="14" y1="74" x2="82" y2="6" class="x"/>',
    };
    const stage = h('div', { class: 'dg-chart' });
    const btns = choices.map(([q, kind, label], i) => h('button', { type: 'button', class: 'dg-q', 'aria-pressed': String(i === 0), onclick: () => show(i) }, h('span', {}, q), h('strong', {}, label)));
    const show = (i) => {
      btns.forEach((b, j) => b.setAttribute('aria-pressed', String(j === i)));
      stage.innerHTML = `<svg viewBox="0 0 96 80" class="dg-${choices[i][1]}" aria-hidden="true">${art[choices[i][1]]}</svg>`;
      anim(stage.firstChild, [{ opacity: 0, transform: 'scale(0.94)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
    };
    show(0);
    return { el: h('div', { class: 'dg dg-choose' }, h('div', { class: 'dg-qs' }, btns), stage) };
  },

  /* Data-driven: a formula with its parts named one by one. */
  anatomy: (spec) => {
    let html = ''; let pos = 0;
    spec.parts.forEach(([part], i) => {
      const at = spec.formula.indexOf(part, pos);
      if (at < 0) return;
      html += esc(spec.formula.slice(pos, at)) + `<span class="dg-part" data-i="${i}" style="--c:var(--ref${i % 8})">${esc(part)}</span>`;
      pos = at + part.length;
    });
    html += esc(spec.formula.slice(pos));
    const line = h('div', { class: 'dg-formula dg-anat-f', html });
    const legend = h('ol', { class: 'dg-legend' }, spec.parts.map(([part, label], i) => h('li', { style: { '--c': `var(--ref${i % 8})` } }, h('code', {}, part), h('span', {}, fill(label)))));
    const result = spec.result ? h('p', { class: 'dg-result' }, '→ ', h('strong', {}, fill(spec.result))) : null;
    const parts = () => [...line.querySelectorAll('.dg-part')];
    const set = (n) => { parts().forEach((p, i) => p.classList.toggle('on', i < n)); [...legend.children].forEach((li, i) => li.classList.toggle('on', i < n)); result?.classList.toggle('on', n > spec.parts.length - 1); };
    return {
      el: h('div', { class: 'dg dg-anat' }, line, legend, result),
      reset: () => set(0), final: () => set(spec.parts.length),
      play: async (wait) => { set(0); await wait(400); for (let k = 1; k <= spec.parts.length; k++) { set(k); anim(legend.children[k - 1], [{ opacity: 0, transform: 'translateX(-8px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' }); await wait(1100); } if (result) anim(result, [{ opacity: 0, transform: 'scale(0.96)' }, { opacity: 1, transform: 'none' }], { spring: 'playful' }); },
    };
  },
  /* Data-driven: before → formula → after, one row at a time. */
  transform: (spec) => {
    const rows = spec.rows.map(([a, f2, b]) => h('div', { class: 'dg-tf-row' }, h('span', { class: 'dg-tf-a' }, fill(a)), h('code', { class: 'dg-tf-f' }, fill(f2)), h('span', { class: 'dg-tf-b' }, fill(b))));
    const set = (n) => rows.forEach((r, i) => { r.classList.toggle('on', i < n); });
    return {
      el: h('div', { class: 'dg dg-tf' }, rows),
      reset: () => set(0), final: () => set(rows.length),
      play: async (wait) => {
        set(0);
        for (let k = 0; k < rows.length; k++) {
          await wait(500); rows[k].classList.add('on');
          anim(rows[k].querySelector('.dg-tf-f'), [{ opacity: 0, transform: 'translateY(6px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
          anim(rows[k].querySelector('.dg-tf-b'), [{ opacity: 0, transform: 'translateX(-10px)' }, { opacity: 1, transform: 'none' }], { spring: 'playful', delay: 280 });
          await wait(900);
        }
      },
    };
  },
  /* Data-driven: a lookup scanning down the first column, then across. */
  lookup: (spec) => {
    const cells = spec.rows.map((r) => r.map((v) => h('span', { class: 'dg-lk-c' }, fill(v))));
    const heads = spec.head.map((v) => h('span', { class: 'dg-lk-h' }, v));
    const table = h('div', { class: 'dg-lk', style: { '--cols': spec.head.length } }, heads, cells.flat());
    const find = h('p', { class: 'dg-lk-find' }, h('span', { class: 'muted' }, 'Find '), h('strong', {}, spec.find), spec.twoWay ? [h('span', { class: 'muted' }, ' · column '), h('strong', {}, spec.twoWay)] : null);
    const out = h('p', { class: 'dg-result' }, '→ ', h('strong', {}, fill(spec.rows[spec.hitRow][spec.col])));
    const code = h('code', { class: 'dg-lk-code' }, spec.formula);
    const clear = () => { [...heads, ...cells.flat()].forEach((c) => c.classList.remove('scan', 'hit', 'ret')); out.classList.remove('on'); };
    const final = () => { clear(); cells[spec.hitRow][0].classList.add('hit'); cells[spec.hitRow][spec.col].classList.add('ret'); if (spec.twoWay) heads[spec.col].classList.add('hit'); out.classList.add('on'); };
    return {
      el: h('div', { class: 'dg dg-lookup' }, find, table, code, out), reset: clear, final,
      play: async (wait) => {
        clear(); await wait(400);
        for (let r = 0; r <= spec.hitRow; r++) { cells.forEach((row) => row[0].classList.remove('scan')); cells[r][0].classList.add(r === spec.hitRow ? 'hit' : 'scan'); await wait(r === spec.hitRow ? 700 : 520); }
        if (spec.twoWay) { for (let c = 1; c <= spec.col; c++) { heads.forEach((x) => x.classList.remove('scan')); heads[c].classList.add(c === spec.col ? 'hit' : 'scan'); await wait(520); } }
        for (let c = 1; c <= spec.col; c++) { cells[spec.hitRow][c].classList.add(c === spec.col ? 'ret' : 'scan'); await wait(380); }
        out.classList.add('on'); anim(out, [{ opacity: 0, transform: 'translateY(6px)' }, { opacity: 1, transform: 'none' }], { spring: 'playful' });
      },
    };
  },
  /* A PivotTable groups rows into one total each. */
  pivot: () => {
    const data = [['East', 420], ['West', 310], ['East', 180], ['North', 260], ['West', 240], ['East', 150], ['North', 90]];
    const colour = { East: 'var(--ref0)', West: 'var(--ref1)', North: 'var(--ref3)' };
    const rows = data.map(([c, v]) => h('div', { class: 'dg-pv-row', style: { '--c': colour[c] } }, h('span', {}, c), h('span', {}, String(v))));
    const totals = Object.keys(colour).map((c) => ({ c, v: 0, el: h('strong', {}, '0') }));
    const sum = h('div', { class: 'dg-pv-sum' }, h('p', { class: 'dg-pv-head' }, h('span', {}, 'Rows: City'), h('span', {}, 'Sum of Revenue')), totals.map((x) => h('div', { class: 'dg-pv-row', style: { '--c': colour[x.c] } }, h('span', {}, x.c), x.el)));
    const set = (n) => { totals.forEach((x) => { x.v = data.slice(0, n).filter((d) => d[0] === x.c).reduce((a, d) => a + d[1], 0); x.el.textContent = String(x.v); }); rows.forEach((r, i) => r.classList.toggle('used', i < n)); };
    return {
      el: h('div', { class: 'dg dg-pivot' }, h('div', { class: 'dg-pv-src' }, rows), h('span', { class: 'dg-pv-arrow', html: icon('arrow') }), sum),
      reset: () => set(0), final: () => set(data.length),
      play: async (wait) => { set(0); await wait(500); for (let k = 1; k <= data.length; k++) { set(k); const tot = totals.find((x) => x.c === data[k - 1][0]); anim(tot.el, [{ transform: 'scale(1.25)' }, { transform: 'none' }], { spring: 'playful' }); await wait(520); } },
    };
  },
  /* Columns, a line on a second axis, and sparklines. */
  combo: () => {
    const units = [610, 580, 690, 720, 760, 740, 930, 840, 820, 900, 1150, 1340];
    const rev = [21.4, 19.9, 23.6, 24.9, 26.3, 25.1, 31.8, 28.4, 27.9, 30.6, 38.9, 45.2];
    const bars = units.map((u, k) => `<rect x="${30 + k * 20}" y="${130 - u / 11}" width="12" height="${u / 11}" rx="2" style="--k:${k}"/>`).join('');
    const line = rev.map((v, k) => `${k ? 'L' : 'M'}${36 + k * 20} ${130 - (v - 10) * 3}`).join(' ');
    const svg = h('div', { class: 'dg-combo', html: `<svg viewBox="0 0 300 150" aria-hidden="true"><g class="ax1">${[0, 500, 1000].map((v) => `<text x="24" y="${134 - v / 11}">${v}</text>`).join('')}</g><g class="bars">${bars}</g><path class="ln" pathLength="1" d="${line}"/><g class="ax2">${[10, 30, 50].map((v) => `<text x="296" y="${134 - (v - 10) * 3}">${v}k</text>`).join('')}</g></svg>` });
    const legend = h('p', { class: 'dg-combo-legend' }, h('span', { class: 'sw bars' }), 'Units (left axis)', h('span', { class: 'sw ln' }), 'Revenue (right axis)');
    const set = (on) => svg.classList.toggle('on', on);
    return {
      el: h('div', { class: 'dg' }, svg, legend), reset: () => set(false), final: () => set(true),
      play: async (wait) => { set(false); await wait(200); set(true); },
    };
  },
  /* One formula fills many cells: the spill unfolds, then gets blocked. */
  spill: () => {
    const cities = ['{city:2}', '{city:0}', '{city:3}', '{city:1}'].map(fill).sort();
    const rows = 6;
    const cells = Array.from({ length: rows }, (_, r) => h('span', { class: 'dg-sp-c' }, ''));
    const col = h('div', { class: 'dg-sp-col' }, h('span', { class: 'dg-sp-h' }), h('span', { class: 'dg-sp-h' }, 'H'), cells.map((c, r) => [h('span', { class: 'dg-sp-n' }, String(r + 1)), c]));
    const outline = h('span', { class: 'dg-sp-box', 'aria-hidden': 'true' });
    cells[0].after(outline);
    const bar = h('code', { class: 'dg-sp-bar' }, '=UNIQUE(C2:C13)');
    const note = h('p', { class: 'dg-cap', 'aria-live': 'polite' });
    const set = (step) => {
      cells.forEach((c, r) => { c.className = 'dg-sp-c'; c.textContent = ''; });
      outline.className = 'dg-sp-box';
      if (step >= 1) { cells[1].textContent = '=UNIQUE(…)'; cells[1].classList.add('f'); }
      if (step === 2 || step === 4) { cities.forEach((x, i) => { cells[1 + i].textContent = x; cells[1 + i].classList.add(i ? 'ghost' : 'anchor'); }); outline.classList.add('on'); }
      if (step === 3) { cells[1].textContent = '#SPILL!'; cells[1].classList.add('err'); cells[3].textContent = 'x'; cells[3].classList.add('block'); outline.classList.add('on', 'blocked'); }
      note.textContent = ['', 'One formula in H2…', '…spills into H2:H5. H2# means all of it.', 'If H4 is not empty, H2 shows #SPILL!.', 'Clear H4 and the list spills again.'][step];
    };
    return {
      el: h('div', { class: 'dg dg-spill' }, h('div', { class: 'dg-sp-wrap' }, col, h('div', { class: 'dg-sp-side' }, bar, note))),
      reset: () => set(0), final: () => set(2),
      play: async (wait) => {
        set(0); await wait(400); set(1); await wait(900); set(2);
        cells.slice(1, 5).forEach((c, i) => anim(c, [{ opacity: 0, transform: 'translateY(-10px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy', delay: i * 70 }));
        anim(outline, [{ clipPath: 'inset(0 0 100% 0)' }, { clipPath: 'inset(0 0 0 0)' }], { spring: 'standard' });
        await wait(1700); set(3); anim(cells[1], [{ transform: 'translateX(-4px)' }, { transform: 'translateX(4px)' }, { transform: 'none' }], { ms: 240, easing: 'linear' });
        await wait(1500); set(4); cells.slice(1, 5).forEach((c, i) => anim(c, [{ opacity: 0 }, { opacity: 1 }], { spring: 'snappy', delay: i * 60 }));
      },
    };
  },
  /* History, a moving average and a straight-line forecast. */
  forecast: () => {
    const u = [420, 445, 470, 455, 500, 520, 515, 560, 590, 610, 640, 700];
    const n = u.length; const xs = u.map((_, i) => i + 1);
    const mx = xs.reduce((a, b) => a + b) / n; const my = u.reduce((a, b) => a + b) / n;
    const b = xs.reduce((a, x, i) => a + (x - mx) * (u[i] - my), 0) / xs.reduce((a, x) => a + (x - mx) ** 2, 0);
    const a0 = my - b * mx;
    const X = (i) => 22 + i * 17; const Y = (v) => 140 - (v - 380) * 0.33;
    const hist = u.map((v, i) => `${i ? 'L' : 'M'}${X(i)} ${Y(v)}`).join(' ');
    const ma = u.map((_, i) => (i < 2 ? null : (u[i] + u[i - 1] + u[i - 2]) / 3)).map((v, i) => (v === null ? '' : `${i === 2 ? 'M' : 'L'}${X(i)} ${Y(v)}`)).join(' ');
    const fc = [n - 1, n, n + 1, n + 2].map((i, k) => `${k ? 'L' : 'M'}${X(i)} ${Y(k ? a0 + b * (i + 1) : u[n - 1])}`).join(' ');
    const svg = h('div', { class: 'dg-fc', html: `<svg viewBox="0 0 300 150" aria-hidden="true"><path class="h" pathLength="1" d="${hist}"/><path class="ma" pathLength="1" d="${ma}"/><path class="fc" d="${fc}"/><line class="now" x1="${X(n - 1) + 8}" y1="10" x2="${X(n - 1) + 8}" y2="144"/></svg>` });
    const legend = h('p', { class: 'dg-combo-legend' }, h('span', { class: 'sw h' }), 'Units', h('span', { class: 'sw ma' }), '3-month average', h('span', { class: 'sw fc' }), 'FORECAST.LINEAR');
    const set = (k) => { svg.dataset.k = String(k); };
    return {
      el: h('div', { class: 'dg' }, svg, legend), reset: () => set(0), final: () => set(3),
      play: async (wait) => { set(0); await wait(200); set(1); await wait(1100); set(2); await wait(1100); set(3); },
    };
  },
  /* Stock falls, hits the reorder point, the order arrives one lead time later. */
  sawtooth: () => {
    const pts = []; let stock = 100; let x = 10; const rop = 46; const ss = 18;
    for (let cyc = 0; cyc < 3; cyc++) { pts.push([x, stock]); const days = (stock - ss) / 4.2; x += days * 3.2; pts.push([x, ss + (cyc === 1 ? -9 : 0)]); stock = 100 + (cyc === 1 ? -9 : 0); pts.push([x, stock]); }
    const Y = (v) => 132 - v * 1.1;
    const d = pts.map(([px, v], i) => `${i ? 'L' : 'M'}${px.toFixed(1)} ${Y(v).toFixed(1)}`).join(' ');
    const svg = h('div', { class: 'dg-saw', html: `<svg viewBox="0 0 300 150" aria-hidden="true"><rect class="ss" x="6" y="${Y(ss)}" width="290" height="${Y(0) - Y(ss)}"/><line class="rop" x1="6" x2="296" y1="${Y(rop)}" y2="${Y(rop)}"/><path class="stk" pathLength="1" d="${d}"/><text x="292" y="${Y(rop) - 4}" text-anchor="end">Reorder point</text><text x="292" y="${Y(ss / 2) + 3}" text-anchor="end">Safety stock</text></svg>` });
    const legend = h('p', { class: 'dg-cap small' }, 'Stock falls each day. When it reaches the reorder point you order, and the delivery arrives one lead time later. In the middle cycle, demand is higher than usual and safety stock covers the gap.');
    const set = (on) => svg.classList.toggle('on', on);
    return { el: h('div', { class: 'dg' }, svg, legend), reset: () => set(false), final: () => set(true), play: async (wait) => { set(false); await wait(200); set(true); } };
  },
  /* A star schema: one fact table, lookups around it. */
  star: () => {
    const fact = h('div', { class: 'dg-st-t fact' }, h('strong', {}, 'Sales'), h('span', {}, 'Order · SKU · Store · Revenue'));
    const dims = [['Products', 'SKU · Product · Category', 'SKU'], ['Stores', 'Store · City · Region', 'Store'], ['Calendar', 'Date · Month · Quarter', 'Date']]
      .map(([n, cols, key]) => h('div', { class: 'dg-st-t' }, h('strong', {}, n), h('span', {}, cols), h('em', {}, `1 → many on ${key}`)));
    const wrap = h('div', { class: 'dg-star' }, dims[0], fact, dims[1], dims[2]);
    const set = (k) => dims.forEach((d, i) => d.classList.toggle('on', i < k));
    return {
      el: h('div', { class: 'dg' }, wrap, h('p', { class: 'dg-cap small' }, 'The fact table (what happened) is in the middle. Each lookup table describes one thing, once. A measure such as =SUM(Sales[Revenue]) can then be split by any of them.')),
      reset: () => set(0), final: () => set(3),
      play: async (wait) => { set(0); for (let k = 1; k <= 3; k++) { await wait(700); set(k); anim(dims[k - 1], [{ opacity: 0, transform: 'scale(0.94)' }, { opacity: 1, transform: 'none' }], { spring: 'playful' }); } },
    };
  },
  /* A drop-down that refuses typos, and a highlight rule. */
  'dv-cf': () => {
    const status = h('div', { class: 'dg-dv' }, h('span', { class: 'dg-dv-cell' }, h('span', { class: 'dg-dv-v' }, 'Pending'), h('span', { class: 'dg-dv-caret' }, '▾')),
      h('div', { class: 'dg-dv-list' }, ['Pending', 'Shipped', 'Delivered'].map((x) => h('span', {}, x))));
    const vals = [420, 1280, 860, 1540, 310, 2150];
    const cells = vals.map((v) => h('span', { class: 'dg-cf-c' }, fill(`{money:${v}}`)));
    const rule = h('p', { class: 'dg-cf-rule' }, h('code', {}, fill('Value > {money:1000}')));
    const set = (n) => { status.classList.toggle('open', n >= 1); status.querySelector('.dg-dv-v').textContent = n >= 2 ? 'Shipped' : 'Pending'; status.classList.toggle('open', n === 1); cells.forEach((c, i) => c.classList.toggle('hot', n >= 3 && vals[i] > 1000)); };
    return {
      el: h('div', { class: 'dg dg-dvcf' }, h('div', {}, h('p', { class: 'kicker' }, 'Data validation'), status), h('div', {}, h('p', { class: 'kicker' }, 'Conditional formatting'), rule, h('div', { class: 'dg-cf' }, cells))),
      reset: () => set(0), final: () => set(3),
      play: async (wait) => { set(0); await wait(600); set(1); await wait(1100); set(2); await wait(900); set(3); cells.filter((c) => c.classList.contains('hot')).forEach((c, i) => anim(c, [{ transform: 'scale(0.92)' }, { transform: 'none' }], { spring: 'playful', delay: i * 120 })); },
    };
  },
};

/* ================================================================== Start */
function start() {
  applySettings();
  buildNav();
  route();
  document.getElementById('boot')?.remove();
  // Offline support: a service worker caches the app after the first visit (not when opened from a file).
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('./sw.js').catch(() => {});
}
start();
