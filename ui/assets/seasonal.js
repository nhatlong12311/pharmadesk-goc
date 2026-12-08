(() => {
  const header = document.querySelector('.workspace-header');
  const scene = header.querySelector('.season-scene');
  const greeting = header.querySelector('.season-greeting');
  const picker = document.querySelector('#themeDialog');
  const modeKey = 'pharmadesk.themeMode';
  const themes = [
    { color: '#755021', art: 'new-year-champagne', greeting: 'Happy New Year 2027' },
    { color: '#87282d', art: 'lunar-new-year', greeting: 'Happy Lunar New Year' },
    { color: '#39674c', art: 'seedling' },
    { color: '#964655', art: 'tulip' },
    { color: '#886319', art: 'sunflower' },
    { color: '#955523', art: 'sun' },
    { color: '#295e83', art: 'water-wave' },
    { color: '#835b81', art: 'lotus' },
    { color: '#4e587e', art: 'full-moon' },
    { color: '#934730', art: 'maple-leaf' },
    { color: '#745542', art: 'hot-beverage' },
    { color: '#18553c', art: null, greeting: 'Merry Christmas' },
  ];

  let midnightTimer;
  function readPreference(key) {
    try { return localStorage.getItem(key); } catch { return null; }
  }
  function savePreference(key, value) {
    try { localStorage.setItem(key, value); } catch { /* Apply in this session. */ }
  }

  let mode = readPreference(modeKey) === 'default' ? 'default' : 'monthly';

  function applyMonth() {
    clearTimeout(midnightTimer);
    if (mode === 'default') {
      delete header.dataset.month;
      header.style.removeProperty('--season-color');
      scene.replaceChildren();
      scene.setAttribute('aria-hidden', 'true');
      greeting.hidden = true;
      greeting.textContent = '';
      return;
    }
    const now = new Date();
    const month = now.getMonth() + 1;
    if (header.dataset.month !== String(month)) {
      const theme = themes[month - 1];
      header.dataset.month = String(month);
      header.style.setProperty('--season-color', theme.color);
      scene.setAttribute('aria-hidden', String(month !== 12));
      if (theme.art) {
        const image = new Image();
        image.alt = '';
        image.src = '/ui/assets/seasons/' + theme.art + '.webp';
        scene.replaceChildren(image);
      } else {
        const value = document.createElement('strong');
        const label = document.createElement('span');
        scene.replaceChildren(value, label);
      }
      greeting.textContent = theme.greeting || '';
      greeting.hidden = !theme.greeting;
    }

    if (month === 12) {
      const days = 25 - now.getDate();
      scene.firstElementChild.textContent = days > 0 ? String(days) : '25/12';
      scene.lastElementChild.textContent = days > 0 ? 'ngày đến Noel' : 'Giáng sinh';
    }

    // Use local midnight and recheck after sleep or a system clock change.
    const midnight = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
    midnightTimer = setTimeout(applyMonth, midnight.getTime() - now.getTime());
  }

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
  });
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden) applyMonth();
  });
  window.addEventListener('pageshow', applyMonth);
  selectMode(mode);
})();
