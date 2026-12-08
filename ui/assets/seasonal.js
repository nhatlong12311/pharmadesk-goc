(() => {
  const header = document.querySelector('.workspace-header');
  const scene = header.querySelector('.season-scene');
  const toggle = header.querySelector('.snow-toggle');
  const themes = [
    { color: '#98501e', art: ['tangerine'] },
    { color: '#95536d', art: ['cherry-blossom'] },
    { color: '#39674c', art: ['seedling'] },
    { color: '#964655', art: ['tulip'] },
    { color: '#886319', art: ['sunflower'] },
    { color: '#955523', art: ['sun'] },
    { color: '#295e83', art: ['water-wave'] },
    { color: '#835b81', art: ['lotus'] },
    { color: '#4e587e', art: ['full-moon'] },
    { color: '#934730', art: ['maple-leaf'] },
    { color: '#745542', art: ['hot-beverage'] },
    { color: '#18594c', art: ['evergreen-tree', 'santa-claus', 'wrapped-gift'] },
  ];

  let midnightTimer;
  let paused = false;
  try {
    paused = localStorage.getItem('pharmadesk.pauseSnow') === 'true';
  } catch { /* The control still works when storage is unavailable. */ }

  function setSnowState() {
    header.classList.toggle('snow-paused', paused);
    const label = paused ? 'Cho tuyết rơi tiếp' : 'Tạm dừng tuyết rơi';
    toggle.title = label;
    toggle.setAttribute('aria-label', label);
  }

  function applyMonth() {
    const now = new Date();
    const month = now.getMonth() + 1;
    if (header.dataset.month !== String(month)) {
      const theme = themes[month - 1];
      header.dataset.month = String(month);
      header.style.setProperty('--season-color', theme.color);
      scene.replaceChildren(...theme.art.map(name => {
        const image = new Image();
        image.alt = '';
        image.src = '/ui/assets/seasons/' + name + '.webp';
        image.className = 'art-' + name;
        return image;
      }));
      toggle.hidden = month !== 12;
    }

    // Use local midnight and recheck after sleep or a system clock change.
    clearTimeout(midnightTimer);
    const midnight = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
    midnightTimer = setTimeout(applyMonth, midnight.getTime() - now.getTime());
  }

  toggle.addEventListener('click', () => {
    paused = !paused;
    setSnowState();
    try {
      localStorage.setItem('pharmadesk.pauseSnow', String(paused));
    } catch { /* Keep the current session preference. */ }
  });
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden) applyMonth();
  });
  window.addEventListener('pageshow', applyMonth);
  setSnowState();
  applyMonth();
})();
