/* Story engine (story.js): scenes, company meters, choices, saving and the performance review.
 * Chapter scripts are data in story-1.js … story-5.js. Story mode always uses the US region pack.
 */
import ch1 from './story-1.js';
import ch2 from './story-2.js';
import ch3 from './story-3.js';
import ch4 from './story-4.js';
import ch5 from './story-5.js';
import { REGIONS } from './regions.js';
import { COMPANY, COMPANY_SHORT } from './strings.js';
import { starsFor } from './grader.js';
import * as E from './engine.js';

export const ROLES = ['Intern', 'Junior Analyst', 'Analyst', 'Senior Analyst', 'Lead Analyst', 'Operations Manager'];
export const CHARACTERS = {
  maya: { name: 'Maya Brooks', role: 'Founder and CEO' },
  rosa: { name: 'Rosa Delgado', role: 'Finance lead' },
  glen: { name: 'Glen Parker', role: 'Warehouse manager' },
  kevin: { name: 'Kevin Lin', role: 'Head of sales' },
};
export const CHAPTERS = [
  ch1,
  ch2,
  ch3,
  ch4,
  ch5,
];

/* Original illustrated avatars (no photos of real people). */
const LOOKS = {
  maya: { bg: '#F6D5C8', skin: '#8D5A3B', hair: '#2B1B14', shirt: '#D9603B', style: 'curls' },
  rosa: { bg: '#CDE8E3', skin: '#C68E63', hair: '#3A2418', shirt: '#22867A', style: 'bun', glasses: true },
  glen: { bg: '#DCD6EA', skin: '#F0C7A2', hair: '#8A6A4F', shirt: '#5E4B73', style: 'cap', cap: '#2F5E93' },
  kevin: { bg: '#F7E3BE', skin: '#E3B48A', hair: '#1D1D1D', shirt: '#E0912E', style: 'swoop', tie: true },
};
export function avatar(id) {
  const L = LOOKS[id]; if (!L) return '';
  const hair = {
    curls: [[22, 19, 7], [29, 14, 7.5], [37, 14, 7.5], [43, 20, 7], [20, 27, 5.5], [44, 28, 5.5]].map(([x, y, r]) => `<circle cx="${x}" cy="${y}" r="${r}" fill="${L.hair}"/>`).join(''),
    bun: `<circle cx="32" cy="11" r="6" fill="${L.hair}"/><path d="M19.5 27c0-9 5.5-14 12.5-14s12.5 5 12.5 14c-3-5-8-7.5-12.5-7.5S22.5 22 19.5 27Z" fill="${L.hair}"/>`,
    cap: `<path d="M19 24c0-8 5.8-12.5 13-12.5S45 16 45 24Z" fill="${L.cap}"/><path d="M40 23.5h10a2 2 0 0 1-2 2.5H40Z" fill="${L.cap}"/>`,
    swoop: `<path d="M20 25c-.5-8 5-13.5 12.5-13.5 6 0 11 3.5 12 9-4-3.5-10-4.5-15-2.5-4 1.6-7 4.2-9.5 7Z" fill="${L.hair}"/>`,
  }[L.style];
  const glasses = L.glasses ? `<g fill="none" stroke="#1E2A33" stroke-width="1.4"><circle cx="27.5" cy="28.5" r="3.6"/><circle cx="36.5" cy="28.5" r="3.6"/><path d="M31.1 28.5h1.8"/></g>` : '';
  const tie = L.tie ? `<path d="M32 50l-2.4 3 2.4 9 2.4-9Z" fill="#2C3E66"/>` : '';
  return `<svg viewBox="0 0 64 64" class="avatar" aria-hidden="true"><circle cx="32" cy="32" r="32" fill="${L.bg}"/><path d="M10 64c1-11 10-17 22-17s21 6 22 17Z" fill="${L.shirt}"/>${tie}<rect x="28" y="38" width="8" height="10" rx="3" fill="${L.skin}"/><circle cx="32" cy="28" r="12.5" fill="${L.skin}"/>${hair}<circle cx="27.5" cy="28.5" r="1.3" fill="#1E2A33"/><circle cx="36.5" cy="28.5" r="1.3" fill="#1E2A33"/>${glasses}<path d="M28.5 33.5c2 2 5 2 7 0" fill="none" stroke="#1E2A33" stroke-width="1.4" stroke-linecap="round"/></svg>`;
}

const US = REGIONS.US;
const money = (v) => E.formatValue(v, { type: 'currency', decimals: Number.isInteger(v) ? 0 : 2 }, US);
/** A chapter starts from the company's results so far (or its own defaults when played out of order). */
const fresh = (C, S) => { const m = C.chapter > 1 && S.story.meters ? { ...S.story.meters } : { ...C.startMeters }; return { scene: 0, meters: m, start: { ...m }, values: {}, choices: {}, stars: {}, hints: {}, failed: {}, done: false }; };

export function mountStory(host, env) {
  const { n, S, save, h, md, icon, anim, reduced, taskView, stars, meterView, t, go } = env;
  const C = CHAPTERS[n - 1];
  S.story.ch[n] ||= fresh(C, S);
  let P = S.story.ch[n];
  let alive = true; let skipTyping = false; let openTask = null;

  const fillS = (text) => String(text)
    .replace(/\{name\}/g, S.story.name || 'there').replace(/\{company\}/g, COMPANY)
    .replace(/\{([$#%]):(\w+)\}/g, (_, kind, k) => {
      const v = vals()[k];
      if (typeof v !== 'number') return '—';
      return kind === '$' ? money(v) : kind === '%' ? E.formatValue(v, { type: 'percent', decimals: 1 }, US) : E.formatValue(Math.round(v), { type: 'number', decimals: 0 }, US);
    });
  /** Values captured from the student's sheets, plus anything the chapter derives from them. */
  const vals = () => ({ ...P.values, ...(C.derive ? C.derive(P.values) : {}) });

  /* Layout */
  const metersHost = h('div', { class: 'story-meters' });
  const header = h('header', { class: 'player-bar' },
    h('a', { class: 'icon-btn', href: '#/story', 'aria-label': t('nav.close'), html: icon('close') }),
    h('span', { class: 'player-badge' }, String(n)),
    h('div', { class: 'player-titles' }, h('span', { class: 'player-title' }, `${t('story.chapter', { n })}: ${C.title}`), h('span', { class: 'player-step' }, `${C.month} · ${COMPANY}`)),
    metersHost);
  const chat = h('div', { class: 'chat', role: 'log', 'aria-live': 'polite', 'aria-label': C.title });
  const action = h('div', { class: 'chat-action' });
  const stage = h('div', { class: 'stage' }, chat, action);
  host.append(header, stage);

  /* Meters with rolling values and a floating delta */
  const renderMeters = () => { metersHost.replaceChildren(meterView(P.meters)); };
  renderMeters();
  const bump = (delta = {}) => {
    const before = { ...P.meters };
    for (const [k, v] of Object.entries(delta)) P.meters[k] = k === 'cash' ? P.meters[k] + v : Math.max(0, Math.min(100, P.meters[k] + v));
    S.story.meters = { ...P.meters };
    save();
    renderMeters();
    for (const [k, v] of Object.entries(delta)) {
      if (!v) continue;
      const m = metersHost.querySelector(`.m-${k}`); if (!m) continue;
      const valEl = m.querySelector('.meter-value');
      const fmt = k === 'cash' ? (x) => E.formatValue(Math.round(x), { type: 'currency', decimals: 0 }, US) : (x) => `${Math.round(x)}%`;
      const chip = h('span', { class: 'meter-delta ' + (v > 0 ? 'up' : 'down') }, (v > 0 ? '+' : '−') + (k === 'cash' ? money(Math.abs(v)) : Math.abs(v) + ' pts'));
      m.append(chip);
      setTimeout(() => chip.remove(), 2600);
      if (!reduced()) {
        // Rolling number: count from the old value to the new one.
        const a = before[k]; const b = P.meters[k]; const t0 = performance.now(); const dur = 700;
        const step = (now) => { const p = Math.min(1, (now - t0) / dur); const e = 1 - (1 - p) ** 3; valEl.textContent = fmt(a + (b - a) * e); if (p < 1 && alive) requestAnimationFrame(step); };
        requestAnimationFrame(step);
        anim(chip, [{ opacity: 0, transform: 'translateY(6px)' }, { opacity: 1, transform: 'none' }], { spring: 'playful' });
      }
    }
  };

  /* Chat lines */
  const msg = (line, { mine = false } = {}) => {
    const who = CHARACTERS[line.who];
    const text = fillS(line.text);
    if (mine) return h('div', { class: 'msg mine' }, h('div', { class: 'bubble' }, text));
    if (!who) return h('div', { class: 'narration' }, h('p', { html: md(text) }));
    return h('div', { class: 'msg' + (line.kind === 'note' ? ' is-note' : '') },
      h('span', { class: 'msg-avatar', html: avatar(line.who) }),
      h('div', { class: 'msg-body' }, h('span', { class: 'msg-who' }, who.name, h('span', { class: 'msg-role' }, ` · ${who.role}`)), h('div', { class: 'bubble', html: md(text) })));
  };
  const scrollDown = () => { const last = chat.lastElementChild; last?.scrollIntoView({ block: 'nearest', behavior: reduced() ? 'auto' : 'smooth' }); };
  const wait = (ms) => new Promise((res) => { if (reduced() || skipTyping) return res(); setTimeout(res, ms); });
  /** Line conditions: a choice made earlier ({ choice, is }) or the student's own numbers ({ value, gt } / { value, lt }). */
  const shows = (c) => {
    if (!c) return true;
    if (c.choice) return P.choices[c.choice] === c.is;
    const v = vals()[c.value]; if (typeof v !== 'number') return c.missing ?? false;
    return (c.gt === undefined || v > c.gt) && (c.lt === undefined || v < c.lt) && (c.gte === undefined || v >= c.gte);
  };
  const visible = (lines) => lines.filter((l) => shows(l.if));
  async function showLines(lines, instant = false, channel = null) {
    if (channel) chat.append(h('div', { class: 'channel' }, channel));
    for (const line of visible(lines)) {
      if (!alive) return;
      if (!instant && !reduced() && !skipTyping && !line.who) await wait(500);
      else if (!instant && !reduced() && !skipTyping) {
        const typing = h('div', { class: 'msg typing' }, h('span', { class: 'msg-avatar', html: avatar(line.who) }), h('div', { class: 'bubble', 'aria-label': t('story.typing', { who: CHARACTERS[line.who].name.split(' ')[0] }) }, h('i'), h('i'), h('i')));
        chat.append(typing); scrollDown();
        await wait(Math.min(1300, 450 + fillS(line.text).length * 9));
        typing.remove();
      }
      const el = msg(line);
      chat.append(el);
      if (!instant) { anim(el, [{ opacity: 0, transform: 'translateY(10px) scale(0.98)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' }); scrollDown(); await wait(220); }
    }
  }
  const continueBtn = (label = t('btn.continue')) => new Promise((res) => {
    const b = h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: () => { action.replaceChildren(); res(); } }, label, h('span', { html: icon('arrow') }));
    action.replaceChildren(b); b.focus({ preventScroll: true });
    anim(b, [{ opacity: 0, transform: 'translateY(6px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
  });

  /* Task scene: a card in the chat that grows into the sheet */
  function taskCard(sc, done) {
    const card = h('div', { class: 'taskcard' + (done ? ' is-done' : '') },
      h('span', { class: 'taskcard-kicker' }, t('story.task')), h('strong', {}, sc.title),
      done ? stars(P.stars[sc.task.id] || 1, 'sm') : null);
    chat.append(card);
    return card;
  }
  function runTask(sc) {
    return new Promise((resolve) => {
      const card = taskCard(sc, false);
      const open = h('button', { type: 'button', class: 'btn btn-primary btn-lg' }, t('story.openSheet'));
      action.replaceChildren(open); open.focus({ preventScroll: true });
      scrollDown();
      open.onclick = () => {
        const reaction = h('div', { class: 'reaction' });
        const tv = taskView(sc.task, {
          R: US, hintWho: 'rosa', hintLabel: t('story.askRosa'), learn: sc.learn, from: `story${n}`,
          saved: { hints: P.hints[sc.task.id] || 0 },
          onHint: (k) => { P.hints[sc.task.id] = k; save(); },
          onFail: () => {
            if (P.failed[sc.task.id] || !sc.fail) return;
            P.failed[sc.task.id] = true; save();
            reaction.replaceChildren(...visible(sc.fail.lines).map((l) => msg(l)));
            anim(reaction, [{ opacity: 0, transform: 'translateY(-6px)' }, { opacity: 1, transform: 'none' }], { spring: 'snappy' });
            bump(sc.fail.meters);
          },
          onPass: (res, hintsUsed) => {
            for (const [k, a1] of Object.entries(sc.task.capture || {})) P.values[k] = tv.grid.wb.value(tv.grid.wb.sheets[0], a1);
            P.stars[sc.task.id] = Math.max(P.stars[sc.task.id] || 0, starsFor(hintsUsed));
            save();
            setTimeout(async () => {
              if (!alive) return;
              tv.destroy(); panel.remove(); openTask = null;
              card.classList.add('is-done'); card.append(stars(P.stars[sc.task.id], 'sm'));
              anim(card, [{ transform: 'scale(0.97)' }, { transform: 'none' }], { spring: 'playful' });
              await showLines(sc.success?.lines || []);
              bump(sc.success?.meters);
              resolve();
            }, reduced() ? 300 : 1100);
          },
        });
        const panel = h('section', { class: 'story-task' }, reaction, tv.el);
        action.replaceChildren(panel);
        openTask = tv;
        panel.style.transformOrigin = 'top center';
        anim(panel, [{ opacity: 0, transform: 'scale(0.96) translateY(-8px)' }, { opacity: 1, transform: 'none' }], { spring: 'standard' });
        panel.scrollIntoView({ block: 'start', behavior: reduced() ? 'auto' : 'smooth' });
      };
    });
  }

  /* Decision scene */
  function decide(sc) {
    return new Promise((resolve) => {
      const opts = h('div', { class: 'decision', role: 'group', 'aria-label': t('story.decide') },
        h('p', { class: 'kicker' }, t('story.decide')),
        sc.options.map((o, i) => h('button', { type: 'button', class: 'option', onclick: async () => {
          P.choices[sc.id] = i; save();
          action.replaceChildren();
          chat.append(msg({ text: o.label }, { mine: true })); scrollDown();
          await showLines(o.lines || []);
          bump(o.meters);
          resolve();
        } }, h('strong', {}, fillS(o.label)), h('span', {}, fillS(o.detail)))));
      action.replaceChildren(opts);
      anim(opts, [{ opacity: 0, transform: 'translateY(8px)' }, { opacity: 1, transform: 'none' }], { spring: 'standard' });
      opts.querySelector('button')?.focus({ preventScroll: true });
    });
  }

  /* Performance review: the chapter's peak and its ending */
  function review() {
    P.done = true; S.story.meters = { ...P.meters };
    // The job title is the highest promotion earned, so replaying an early chapter never demotes you.
    const best = CHAPTERS.filter((c, i) => S.story.ch[i + 1]?.done).pop();
    S.story.title = best ? best.promotion : C.promotion;
    save();
    const oldTitle = h('span', { class: 'title-old' }, C.role);
    const newTitle = h('span', { class: 'title-new' }, C.promotion);
    const taskScenes = C.scenes.filter((s) => s.type === 'task');
    const rows = ['cash', 'happy', 'stock'].map((k) => {
      const f = k === 'cash' ? (x) => E.formatValue(x, { type: 'currency', decimals: 0 }, US) : (x) => `${Math.round(x)}%`;
      const d = P.meters[k] - P.start[k];
      return h('li', {}, h('span', {}, t('story.' + k)), h('span', { class: 'muted' }, `${f(P.start[k])} → `), h('strong', {}, f(P.meters[k])), h('span', { class: 'delta ' + (d >= 0 ? 'up' : 'down') }, `${d >= 0 ? '+' : '−'}${k === 'cash' ? E.formatValue(Math.abs(d), { type: 'currency', decimals: 0 }, US) : Math.abs(Math.round(d))}`));
    });
    const card = h('section', { class: 'review card' },
      h('p', { class: 'kicker' }, t('story.review')),
      h('h2', { class: 'h1' }, t('story.promoted', { title: C.promotion })),
      h('p', { class: 'title-morph', 'aria-label': `${C.role} → ${C.promotion}` }, oldTitle, h('span', { class: 'arrow', html: icon('arrow') }), newTitle),
      h('div', { class: 'review-grid' },
        h('div', {}, h('h3', { class: 'h3' }, t('story.skills')), h('ul', { class: 'chips' }, C.skills.map((s) => h('li', { class: 'chip' }, s)))),
        h('div', {}, h('h3', { class: 'h3' }, t('story.starsEarned')), h('ul', { class: 'review-stars' }, taskScenes.map((s) => h('li', {}, h('span', {}, s.title), stars(P.stars[s.task.id] || 1, 'sm'))))),
        h('div', {}, h('h3', { class: 'h3' }, t('story.meterResults')), h('ul', { class: 'review-meters' }, rows))),
      C.ending ? h('div', { class: 'ending' }, (C.ending.lines || []).map((l) => h('p', { html: md(fillS(l)) }))) : null,
      h('div', { class: 'review-actions' },
        CHAPTERS[n]?.scenes && env.storyUnlocked?.(n + 1) ? h('a', { class: 'btn btn-primary btn-lg', href: `#/story/${n + 1}` }, t('story.next', { n: n + 1 })) : h('a', { class: 'btn btn-primary btn-lg', href: '#/story' }, t('btn.backToStory')),
        h('button', { type: 'button', class: 'btn btn-ghost', onclick: () => { S.story.ch[n] = fresh(C, S); S.story.ch[n].done = true; save(); go('#/story'); setTimeout(() => go(`#/story/${n}`), 30); } }, t('story.replay'))));
    action.replaceChildren(card);
    card.querySelector('h2').setAttribute('tabindex', '-1'); card.querySelector('h2').focus({ preventScroll: true });
    card.scrollIntoView({ block: 'start', behavior: reduced() ? 'auto' : 'smooth' });
    if (!reduced()) {
      anim(card, [{ opacity: 0, transform: 'translateY(16px)' }, { opacity: 1, transform: 'none' }], { spring: 'standard' });
      anim(newTitle, [{ opacity: 0, transform: 'scale(0.6)' }, { opacity: 1, transform: 'none' }], { spring: 'playful', delay: 450 });
      oldTitle.animate([{ textDecorationColor: 'transparent' }, { textDecorationColor: 'currentColor' }], { duration: 400, delay: 200, fill: 'forwards' });
    }
  }

  /* Rebuild what already happened, instantly */
  function replayHistory() {
    for (let i = 0; i < P.scene; i++) {
      const sc = C.scenes[i];
      if (sc.type === 'chat') showLines(sc.lines, true, sc.channel);
      if (sc.type === 'task') { showLines(sc.intro || [], true); taskCard(sc, true); showLines(sc.success?.lines || [], true); }
      if (sc.type === 'decision') {
        showLines(sc.lines, true);
        const o = sc.options[P.choices[sc.id]];
        if (o) { chat.append(msg({ text: o.label }, { mine: true })); showLines(o.lines || [], true); }
      }
    }
  }

  async function play() {
    replayHistory();
    if (P.done && P.scene >= C.scenes.length - 1) { P.scene = C.scenes.length - 1; review(); return; }
    for (let i = P.scene; i < C.scenes.length && alive; i++) {
      const sc = C.scenes[i];
      skipTyping = false;
      if (sc.type === 'chat') { await showLines(sc.lines, false, sc.channel); if (!alive) return; if (C.scenes[i + 1]?.type !== 'review') await continueBtn(); }
      else if (sc.type === 'task') { await showLines(sc.intro || []); await runTask(sc); }
      else if (sc.type === 'decision') { await showLines(sc.lines); await decide(sc); }
      else if (sc.type === 'review') { await continueBtn(t('story.review')); review(); }
      if (!alive) return;
      P.scene = Math.max(P.scene, sc.type === 'review' ? i : i + 1);
      save();
    }
  }

  function askName() {
    const input = h('input', { class: 'text-in', placeholder: t('story.namePh'), maxlength: '30', autocomplete: 'given-name', value: S.name || '' });
    const go2 = () => { const v = input.value.trim(); if (!v) { input.focus(); return; } S.story.name = v; if (!S.name) S.name = v; save(); action.replaceChildren(); play(); };
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter') go2(); });
    action.replaceChildren(h('div', { class: 'name-card card' },
      h('div', { class: 'cast-row small' }, Object.keys(CHARACTERS).map((id) => h('span', { html: avatar(id) }))),
      h('label', { class: 'field' }, h('span', { class: 'h3' }, t('story.nameQ', { company: COMPANY })), input),
      h('button', { type: 'button', class: 'btn btn-primary btn-lg', onclick: go2 }, t('story.nameGo'))));
    setTimeout(() => input.focus(), 50);
  }

  // Tap the chat while someone is typing to see the rest of the scene at once.
  chat.addEventListener('click', () => { skipTyping = true; });

  return {
    start: () => { if (!S.story.name) askName(); else play(); },
    destroy: () => { alive = false; openTask?.destroy(); },
  };
}

export { COMPANY_SHORT };
