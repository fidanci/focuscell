{
  const root = document.documentElement;
  const reduce = matchMedia('(prefers-reduced-motion: reduce)');
  const store = (k, v) => { try { localStorage.setItem(k, v); } catch (e) {} };

  // Theme: dark by default, the visitor's choice is remembered.
  const themeBtn = document.getElementById('theme');
  const setThemeLabel = () => {
    const dark = root.dataset.theme !== 'light';
    themeBtn.setAttribute('aria-label', dark ? themeBtn.dataset.light : themeBtn.dataset.dark);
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
  const choose = code => store('fc-lang', code);
  for (const a of document.querySelectorAll('.lang a')) a.addEventListener('click', () => choose(a.hreflang === 'tr' ? 'tr-tr' : 'en-us'));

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
    toggleLabel.textContent = st.on ? toggle.dataset.on : toggle.dataset.off;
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

  // Copy button of the install command.
  const copyBtn = document.getElementById('copy');
  const copyLabel = copyBtn.textContent;
  copyBtn.addEventListener('click', async () => {
    const cmd = document.getElementById('cmd');
    try { await navigator.clipboard.writeText(cmd.textContent); } catch (e) {
      // No clipboard access: select the command so Ctrl+C copies it.
      getSelection().selectAllChildren(cmd);
      return;
    }
    copyBtn.textContent = copyBtn.dataset.done;
    setTimeout(() => { copyBtn.textContent = copyLabel; }, 2000);
  });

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

  // Language list laid out as a sheet: the search box is the formula bar.
  const lp = document.getElementById('lp');
  const lpBtn = document.getElementById('lp-btn');
  const lpIn = document.getElementById('lp-in');
  const lpRef = document.getElementById('lp-ref');
  const lpCount = document.getElementById('lp-count');
  const lpEmpty = document.getElementById('lp-empty');
  const lpRows = [...lp.querySelectorAll('.lp-body .lp-row')];
  const fold = t => String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/ı/g, 'i').toLowerCase();
  let shown = lpRows, hi = 0, named = false;
  // Column B: each language's name in this page's language, from the browser.
  function nameLanguages() {
    if (named) return;
    named = true;
    let dn = null;
    try { dn = new Intl.DisplayNames([root.lang], { type: 'language' }); } catch (e) {}
    for (const row of lpRows) {
      let name = null;
      try { name = dn && dn.of(row.getAttribute('hreflang')); } catch (e) {}
      if (name && name !== row.getAttribute('hreflang')) {
        const loc = row.querySelector('.loc');
        loc.textContent = name.charAt(0).toLocaleUpperCase(root.lang) + name.slice(1);
        row.dataset.s += ' ' + name;
      }
    }
  }
  function lpHi(i, scroll) {
    if (!shown.length) { lpRef.textContent = '#N/A'; lpIn.removeAttribute('aria-activedescendant'); return; }
    hi = Math.max(0, Math.min(shown.length - 1, i));
    shown.forEach((r, j) => r.classList.toggle('hi', j === hi));
    lpRef.textContent = 'A' + (hi + 2);
    lpIn.setAttribute('aria-activedescendant', shown[hi].id);
    if (scroll) shown[hi].scrollIntoView({ block: 'nearest' });
  }
  function lpFilter() {
    const q = fold(lpIn.value.trim());
    shown = [];
    for (const row of lpRows) {
      const ok = !q || fold(row.dataset.s).includes(q);
      row.hidden = !ok;
      row.classList.remove('hi');
      if (ok) { shown.push(row); row.firstElementChild.textContent = shown.length + 1; }
    }
    lpCount.textContent = lp.dataset.count.replace('{n}', shown.length).replace('{total}', lp.dataset.total);
    lpEmpty.hidden = shown.length > 0;
    lpEmpty.textContent = lp.dataset.none.replace('{q}', lpIn.value.trim());
    const cur = shown.findIndex(r => r.classList.contains('cur'));
    lpHi(q || cur < 0 ? 0 : cur, true);
  }
  function lpOpen(open) {
    lp.hidden = !open;
    lpBtn.setAttribute('aria-expanded', open);
    if (open) { nameLanguages(); lpIn.value = ''; lpFilter(); lpIn.focus(); }
  }
  lpBtn.addEventListener('click', () => lpOpen(lp.hidden));
  document.getElementById('lp-x').addEventListener('click', () => { lpOpen(false); lpBtn.focus(); });
  lpIn.addEventListener('input', lpFilter);
  lpIn.addEventListener('keydown', e => {
    const step = { ArrowDown: 1, ArrowUp: -1, PageDown: 8, PageUp: -8 }[e.key];
    if (step) { e.preventDefault(); lpHi(hi + step, true); }
    else if (e.key === 'Enter' && shown[hi]) { e.preventDefault(); shown[hi].click(); }
  });
  lp.addEventListener('keydown', e => { if (e.key === 'Escape') { lpOpen(false); lpBtn.focus(); } });
  lpRows.forEach(row => row.addEventListener('click', () => choose(row.dataset.c)));
  document.addEventListener('pointerdown', e => { if (!lp.hidden && !lp.contains(e.target) && !lpBtn.contains(e.target)) lpOpen(false); });

  // Suggestion banner: offer the page in the browser's language, once, without redirecting.
  function suggest() {
    const list = window.FC_LANGS;
    const here = document.body.dataset.lang;
    let saved = null;
    try { saved = localStorage.getItem('fc-lang') || localStorage.getItem('fc-sug-off'); } catch (e) {}
    if (!list || saved) return;
    const codes = list.map(x => x[0]);
    const prefer = { en: 'en-us', es: 'es-es', fr: 'fr-fr', pt: 'pt-br', zh: 'zh-cn', bn: 'bn-in', ca: 'ca-es', sr: 'sr-latn-rs', no: 'nb-no', nb: 'nb-no', tl: 'fil-ph', iw: 'he-il' };
    const script = { 'zh-hant': 'zh-tw', 'zh-hk': 'zh-tw', 'zh-mo': 'zh-tw', 'zh-hans': 'zh-cn', 'zh-sg': 'zh-cn', 'sr-cyrl': 'sr-cyrl-rs', 'sr-latn': 'sr-latn-rs' };
    let want = null;
    for (const raw of navigator.languages || [navigator.language || '']) {
      const l = raw.toLowerCase();
      want = codes.includes(l) ? l : script[l] || script[l.split('-').slice(0, 2).join('-')] || null;
      if (!want) {
        const base = l.split('-')[0];
        const same = codes.filter(c => c.split('-')[0] === base);
        want = same.length ? (prefer[base] && codes.includes(prefer[base]) ? prefer[base] : same[0]) : (prefer[base] || null);
      }
      if (want) break;
    }
    if (!want || want === here) return;
    const hit = list.find(x => x[0] === want);
    if (!hit) return;
    const href = document.body.dataset.root + (hit[1] ? hit[1] + '/' : '');
    const bar = document.createElement('div');
    bar.className = 'sug';
    bar.setAttribute('role', 'region');
    bar.setAttribute('aria-label', hit[2]);
    bar.lang = hit[0];
    bar.dir = ['ar', 'he', 'fa', 'ur', 'ps', 'prs', 'ug', 'sd'].includes(want.split('-')[0]) ? 'rtl' : 'ltr';
    bar.innerHTML = '<div class="wrap sug-in"><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3c3 3.5 3 14.5 0 18M12 3c-3 3.5-3 14.5 0 18"/></svg><span></span><a class="sug-go"></a><button type="button" class="sug-x">×</button></div>';
    bar.querySelector('span').textContent = hit[2];
    const go = bar.querySelector('.sug-go');
    go.textContent = hit[3];
    go.href = href;
    go.hreflang = hit[0];
    go.addEventListener('click', () => choose(want));
    const x = bar.querySelector('.sug-x');
    x.setAttribute('aria-label', hit[4]);
    x.title = hit[4];
    x.addEventListener('click', () => { store('fc-sug-off', '1'); bar.remove(); });
    document.body.prepend(bar);
  }
  if (document.readyState === 'complete') suggest(); else addEventListener('load', suggest);
}

// Seasonal snow, 20 December to 10 January by the visitor's own date.
// ?snow=1 shows it on any date, ?snow=0 hides it. Off for visitors who ask for reduced motion.
{
  const q = new URLSearchParams(location.search).get('snow');
  const now = new Date(), m = now.getMonth() + 1, d = now.getDate();
  const season = (m === 12 && d >= 20) || (m === 1 && d <= 10);
  if ((q === '1' || (q !== '0' && season)) && !matchMedia('(prefers-reduced-motion: reduce)').matches) {
    const cv = document.createElement('canvas');
    cv.setAttribute('aria-hidden', 'true');
    cv.style.cssText = 'position:fixed;inset:0;width:100%;height:100%;pointer-events:none;z-index:40';
    document.body.append(cv);
    const cx = cv.getContext('2d');
    let W = 0, H = 0, flakes = [], t = 0;
    const flake = above => ({
      x: Math.random() * W, y: above ? -10 : Math.random() * H,
      r: 0.8 + Math.random() * 2.2, v: 0.35 + Math.random() * 0.9, ph: Math.random() * 6.3, sw: 0.3 + Math.random() * 0.7
    });
    function resize() {
      const dpr = Math.min(2, devicePixelRatio || 1);
      W = innerWidth; H = innerHeight;
      cv.width = W * dpr; cv.height = H * dpr;
      cx.setTransform(dpr, 0, 0, dpr, 0, 0);
      const want = Math.round(Math.min(150, W / 9));
      while (flakes.length < want) flakes.push(flake(false));
      flakes.length = want;
    }
    function frame() {
      requestAnimationFrame(frame);
      t++;
      const wind = Math.sin(t / 400) * 0.4;
      cx.clearRect(0, 0, W, H);
      cx.fillStyle = document.documentElement.dataset.theme === 'light' ? '#b9cadc' : 'rgba(255,255,255,.85)';
      cx.beginPath();
      for (const f of flakes) {
        f.y += f.v;
        f.x += wind + Math.sin(t / 60 + f.ph) * f.sw * 0.5;
        if (f.x < -5) f.x = W + 5; else if (f.x > W + 5) f.x = -5;
        if (f.y > H + 10) Object.assign(f, flake(true));
        cx.moveTo(f.x + f.r, f.y);
        cx.arc(f.x, f.y, f.r, 0, 6.2832);
      }
      cx.fill();
    }
    addEventListener('resize', resize);
    resize();
    requestAnimationFrame(frame);
  }
}
