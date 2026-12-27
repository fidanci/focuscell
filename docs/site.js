{
  const root = document.documentElement;
  const reduce = matchMedia('(prefers-reduced-motion: reduce)');
  const tr = root.lang === 'tr';
  const store = (k, v) => { try { localStorage.setItem(k, v); } catch (e) {} };

  // Theme: dark by default, the visitor's choice is remembered.
  const themeBtn = document.getElementById('theme');
  const setThemeLabel = () => {
    const dark = root.dataset.theme !== 'light';
    themeBtn.setAttribute('aria-label', tr ? (dark ? 'Açık moda geç' : 'Koyu moda geç') : (dark ? 'Switch to light mode' : 'Switch to dark mode'));
    themeBtn.title = themeBtn.getAttribute('aria-label');
  };
  themeBtn.addEventListener('click', () => {
    root.dataset.theme = root.dataset.theme === 'light' ? 'dark' : 'light';
    store('fc-theme', root.dataset.theme);
    setThemeLabel();
    paint();
  });
  setThemeLabel();

  // Language links remember the choice.
  for (const a of document.querySelectorAll('.lang a')) a.addEventListener('click', () => store('fc-lang', a.hreflang));

  // Live demo sheet.
  const grid = document.getElementById('grid');
  const scroller = document.getElementById('sheet-scroll');
  const sheet = document.getElementById('sheet');
  const rows = [...grid.querySelectorAll('.data')];
  const heads = [...document.querySelectorAll('#sheet .cols span:not(:first-child)')];
  const titles = [...grid.querySelectorAll('.titles .c')].map(c => c.textContent);
  const refEl = document.getElementById('ref');
  const valEl = document.getElementById('val');
  const toggle = document.getElementById('toggle');
  const toggleLabel = document.getElementById('toggle-label');
  const st = { r: 2, c: 1, on: true, rgb: '47,210,122', op: 1, mode: 'both', touched: false };
  const letters = 'ABCDEFGH';

  function paint() {
    const dark = root.dataset.theme !== 'light';
    const alpha = (dark ? [0.16, 0.28, 0.44] : [0.12, 0.22, 0.36])[st.op];
    root.style.setProperty('--band', 'rgba(' + st.rgb + ',' + alpha + ')');
    grid.style.setProperty('--r', st.r);
    grid.style.setProperty('--c', st.c);
    grid.classList.toggle('off', !st.on);
    grid.classList.toggle('m-row', st.mode === 'row');
    grid.classList.toggle('m-col', st.mode === 'col');
    rows.forEach((row, ri) => [...row.querySelectorAll('.c')].forEach((cell, ci) => cell.classList.toggle('on', st.on && (ri === st.r || ci === st.c))));
    heads.forEach((h, i) => h.classList.toggle('on', st.on && i === st.c));
    refEl.textContent = letters[st.c] + (st.r + 2);
    valEl.textContent = titles[st.c] + ': ' + rows[st.r].querySelectorAll('.c')[st.c].textContent;
  }

  function move(r, c, user) {
    const colChanged = c !== st.c;
    st.r = Math.max(0, Math.min(rows.length - 1, r));
    st.c = Math.max(0, Math.min(7, c));
    if (user) st.touched = true;
    paint();
    if (colChanged) reveal();
  }

  // On a narrow screen the sheet scrolls sideways: bring the selected column into view.
  function reveal() {
    if (scroller.scrollWidth <= scroller.clientWidth) return;
    const cw = (scroller.scrollWidth - 40) / 8, left = 40 + st.c * cw, right = left + cw, pad = 12;
    let x = null;
    if (left < scroller.scrollLeft + 40 + pad) x = left - 40 - pad;
    else if (right > scroller.scrollLeft + scroller.clientWidth - pad) x = right - scroller.clientWidth + pad;
    if (x !== null) scroller.scrollTo({ left: Math.max(0, x), behavior: reduce.matches ? 'auto' : 'smooth' });
  }

  rows.forEach((row, ri) => row.querySelectorAll('.c').forEach((cell, ci) => cell.addEventListener('click', () => move(ri, ci, true))));
  sheet.addEventListener('keydown', e => {
    const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
    if (!d) return;
    e.preventDefault();
    move(st.r + d[0], st.c + d[1], true);
  });

  toggle.addEventListener('click', () => {
    st.on = !st.on; st.touched = true;
    toggle.setAttribute('aria-pressed', st.on);
    toggleLabel.textContent = tr ? (st.on ? 'Vurgu açık' : 'Vurgu kapalı') : (st.on ? 'Highlight on' : 'Highlight off');
    paint();
  });
  const group = (sel, apply) => {
    const btns = [...document.querySelectorAll(sel)];
    btns.forEach(b => b.addEventListener('click', () => {
      btns.forEach(x => x.setAttribute('aria-pressed', x === b));
      st.touched = true;
      apply(b.dataset.v);
      paint();
    }));
  };
  group('.sw', v => { st.rgb = v; });
  group('[data-g=op]', v => { st.op = +v; });
  group('[data-g=mode]', v => { st.mode = v; });

  // When nobody touches it, the highlight wanders on its own.
  const path = [[2, 1], [5, 4], [8, 2], [4, 6], [10, 5], [1, 3], [7, 7], [3, 0]];
  let step = 0;
  setInterval(() => {
    if (st.touched || reduce.matches || document.hidden) return;
    step = (step + 1) % path.length;
    move(path[step][0], path[step][1], false);
  }, 1300);
  paint();

  // FAQ laid out as a sheet: the chosen row opens and its answer shows in the formula bar.
  const fqRows = [...document.querySelectorAll('.fq-row')];
  const fqRef = document.getElementById('fq-ref');
  const fqVal = document.getElementById('fq-val');
  function pickFaq(i, focus) {
    fqRows.forEach((r, j) => { r.classList.toggle('on', j === i); r.setAttribute('aria-expanded', j === i); });
    fqRef.textContent = 'B' + (i + 2);
    fqVal.textContent = fqRows[i].querySelector('.fq-a').textContent;
    if (focus) fqRows[i].focus();
  }
  fqRows.forEach((row, i) => {
    row.addEventListener('click', () => pickFaq(i));
    row.addEventListener('keydown', e => {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); pickFaq(i); }
      else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        pickFaq(Math.max(0, Math.min(fqRows.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1))), true);
      }
    });
  });
  pickFaq(0);
}
