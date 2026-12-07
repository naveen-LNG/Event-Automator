// ui-fx.js — purely additive motion & HUD layer for the Event Automator.
//
// Contract: this file never touches app state, never calls window.api, and
// never changes any element app.js reads or writes. It only:
//   1. renders an XP-style "quest progress" bar for the Main Events pipeline,
//      derived by observing the .status-* classes app.js already sets,
//   2. opens the docked console from its Log button or Ctrl+`, and
//      auto-lights it while any pipeline step is running.
// If anything here throws, the app is unaffected — every entry point is wrapped.
(() => {
  'use strict';
  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
  const safe = (fn) => { try { fn(); } catch (e) { console.warn('[ui-fx]', e); } };

  // ---- 1. quest progress bar for the pipeline checklist -------------------
  safe(() => {
    const list = $('#checklist-container');
    if (!list) return;
    const card = list.closest('.stacked-card');
    if (!card) return;
    const title = $('.card-title', card);

    const wrap = document.createElement('div');
    wrap.className = 'quest-progress';
    wrap.setAttribute('aria-hidden', 'true');
    wrap.innerHTML =
      '<div class="quest-progress-head">' +
        '<span class="quest-progress-label">Pipeline progress</span>' +
        '<span class="quest-progress-count">0 / 0</span>' +
      '</div>' +
      '<div class="quest-progress-track"><div class="quest-progress-fill"></div><div class="quest-progress-ticks"></div></div>';
    if (title && title.nextSibling) card.insertBefore(wrap, title.nextSibling); else card.insertBefore(wrap, list);

    const fill = $('.quest-progress-fill', wrap);
    const count = $('.quest-progress-count', wrap);
    const ticks = $('.quest-progress-ticks', wrap);
    const consoleSection = $('.console-section');
    let timer = 0;

    const update = () => {
      timer = 0;
      const items = $$('.checklist-item', list);
      const total = items.length;
      const done = $$('.status-success', list).length;
      const running = $$('.status-running', list).length;
      const failed = $$('.status-error', list).length;
      const pct = total ? Math.round((done / total) * 100) : 0;
      fill.style.width = pct + '%';
      count.textContent = total ? `${done} / ${total}` : '—';
      wrap.dataset.state = failed ? 'error' : running ? 'running' : (total && done === total) ? 'complete' : 'idle';
      // One tick per step, so the bar reads as segments rather than a slider.
      if (ticks.childElementCount !== total) {
        ticks.innerHTML = '';
        for (let i = 1; i < total; i++) {
          const t = document.createElement('i');
          t.style.left = ((i / total) * 100).toFixed(2) + '%';
          ticks.appendChild(t);
        }
      }
      if (consoleSection) consoleSection.classList.toggle('console-live', running > 0);
    };
    const schedule = () => { if (!timer) timer = setTimeout(update, 16); };
    new MutationObserver(schedule).observe(list, { childList: true, subtree: true, attributes: true, attributeFilter: ['class'] });
    schedule();
  });

  // ---- 2. console toggle: button, Ctrl+`, Clear ---------------------------
  safe(() => {
    const section = $('.console-section');
    const btn = $('#console-toggle');
    if (!section || !btn) return;
    const toggle = () => btn.setAttribute('aria-expanded', String(section.classList.toggle('console-pinned')));
    btn.addEventListener('click', toggle);
    document.addEventListener('keydown', (e) => { if (e.ctrlKey && e.key === '`') { e.preventDefault(); toggle(); } });
    $('#console-clear-btn').addEventListener('click', () => { $('#console-scrollview').textContent = ''; });
  });
})();
