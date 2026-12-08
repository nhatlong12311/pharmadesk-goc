(() => {
  const header = document.querySelector('.workspace-header');
  const scene = header.querySelector('.season-scene');
  const toggle = header.querySelector('.snow-toggle');
  const greeting = header.querySelector('.christmas-greeting');
  const reducedMotion = matchMedia('(prefers-reduced-motion: reduce)');
  const picker = document.querySelector('#themeDialog');
  const modeKey = 'pharmadesk.themeMode';
  const snowKey = 'pharmadesk.pauseSnow';
  const themes = [
    { color: '#98501e', art: 'tangerine' },
    { color: '#95536d', art: 'cherry-blossom' },
    { color: '#39674c', art: 'seedling' },
    { color: '#964655', art: 'tulip' },
    { color: '#886319', art: 'sunflower' },
    { color: '#955523', art: 'sun' },
    { color: '#295e83', art: 'water-wave' },
    { color: '#835b81', art: 'lotus' },
    { color: '#4e587e', art: 'full-moon' },
    { color: '#934730', art: 'maple-leaf' },
    { color: '#745542', art: 'hot-beverage' },
    { color: '#18594c', art: 'christmas-still-life' },
  ];

  let midnightTimer;
  function readPreference(key) {
    try { return localStorage.getItem(key); } catch { return null; }
  }
  function savePreference(key, value) {
    try { localStorage.setItem(key, value); } catch { /* Apply in this session. */ }
  }

  let paused = readPreference(snowKey) === 'true';
  let mode = readPreference(modeKey) === 'default' ? 'default' : 'monthly';

  function clearBursts() {
    document.querySelectorAll('.snow-burst').forEach(burst => burst.remove());
  }

  function burstAt(x, y) {
    if (header.dataset.month !== '12' || paused || reducedMotion.matches) return;
    const active = document.querySelectorAll('.snow-burst');
    if (active.length >= 4) active[0].remove();
    const burst = document.createElement('div');
    burst.className = 'snow-burst';
    burst.setAttribute('aria-hidden', 'true');
    burst.style.setProperty('--snow-x', x + 'px');
    burst.style.setProperty('--snow-y', y + 'px');
    for (let i = 0; i < 9; i++) {
      const flake = document.createElement('span');
      flake.textContent = i % 3 === 0 ? '•' : '❄︎';
      const angle = 2 * Math.PI * (i + Math.random() * 0.4) / 9;
      const distance = 32 + Math.random() * 34;
      flake.style.setProperty('--dx', Math.cos(angle) * distance + 'px');
      flake.style.setProperty('--dy', Math.sin(angle) * distance + 'px');
      flake.style.setProperty('--spin', (Math.random() - 0.5) * 120 + 'deg');
      burst.append(flake);
    }
    // A manual popover can paint over modal dialogs without taking their focus.
    if (typeof burst.showPopover === 'function') {
      burst.popover = 'manual';
      document.body.append(burst);
      burst.showPopover();
    } else {
      (document.activeElement?.closest('dialog[open]') || document.body).append(burst);
    }
    setTimeout(() => burst.remove(), 660);
  }

  document.addEventListener('click', event => {
    if (header.dataset.month !== '12' || paused || reducedMotion.matches) return;
    const button = event.target.closest?.('button');
    if (!button || button === toggle || button.disabled) return;
    const bounds = button.getBoundingClientRect();
    const x = event.detail ? event.clientX : bounds.left + bounds.width / 2;
    const y = event.detail ? event.clientY : bounds.top + bounds.height / 2;
    // Wait for the button's action so a newly opened dialog stays interactive.
    requestAnimationFrame(() => burstAt(x, y));
  }, { capture: true, passive: true });
  reducedMotion.addEventListener('change', clearBursts);

  function setSnowState() {
    header.classList.toggle('snow-paused', paused);
    if (paused) clearBursts();
    const label = paused ? 'Cho tuyết rơi tiếp' : 'Tạm dừng tuyết rơi';
    toggle.title = label;
    toggle.setAttribute('aria-label', label);
  }

  function applyMonth() {
    clearTimeout(midnightTimer);
    if (mode === 'default') {
      delete header.dataset.month;
      header.style.removeProperty('--season-color');
      scene.replaceChildren();
      toggle.hidden = true;
      greeting.hidden = true;
      clearBursts();
      return;
    }
    const now = new Date();
    const month = now.getMonth() + 1;
    if (header.dataset.month !== String(month)) {
      const theme = themes[month - 1];
      header.dataset.month = String(month);
      header.style.setProperty('--season-color', theme.color);
      const image = new Image();
      image.alt = '';
      image.src = '/ui/assets/seasons/' + theme.art + '.webp';
      scene.replaceChildren(image);
      toggle.hidden = month !== 12;
      greeting.hidden = month !== 12;
      if (month !== 12) clearBursts();
    }

    // Use local midnight and recheck after sleep or a system clock change.
    const midnight = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
    midnightTimer = setTimeout(applyMonth, midnight.getTime() - now.getTime());
  }

  toggle.addEventListener('click', () => {
    paused = !paused;
    setSnowState();
    savePreference(snowKey, String(paused));
  });

  function selectMode(value) {
    mode = value === 'default' ? 'default' : 'monthly';
    for (const choice of picker.querySelectorAll('.theme-choice')) {
      choice.setAttribute('aria-pressed', String(choice.value === mode));
    }
    applyMonth();
  }

  document.querySelector('#chooseTheme').addEventListener('click', () => picker.showModal());
  picker.querySelector('form').addEventListener('submit', event => {
    const value = event.submitter?.value;
    if (value === 'default' || value === 'monthly') {
      selectMode(value);
      savePreference(modeKey, mode);
    }
  });
  window.addEventListener('storage', event => {
    if (event.key === modeKey || event.key === null) selectMode(readPreference(modeKey));
    if (event.key === snowKey || event.key === null) {
      paused = readPreference(snowKey) === 'true';
      setSnowState();
    }
  });
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden) applyMonth();
  });
  window.addEventListener('pageshow', applyMonth);
  setSnowState();
  selectMode(mode);
})();
