(() => {
  const header = document.querySelector('.workspace-header');
  const scene = header.querySelector('.season-scene');
  const greeting = header.querySelector('.season-greeting');
  const picker = document.querySelector('#themeDialog');
  const modeKey = 'pharmadesk.themeMode';
  const months = [
    { id: 'january', color: '#1c3963', name: 'Happy New Year' },
    { id: 'february', color: '#90232a', name: 'Happy Lunar New Year' },
    { id: 'march', color: '#923657', name: 'Quốc tế Phụ nữ', date: '08/03' },
    { id: 'april', color: '#925128', name: 'Thống nhất đất nước', date: '30/04' },
    { id: 'may', color: '#195078', name: 'Quốc tế Lao động', date: '01/05' },
    { id: 'june', color: '#006780', name: 'Quốc tế Thiếu nhi', date: '01/06' },
    { id: 'july', color: '#364064', name: 'Thương binh – Liệt sĩ', date: '27/07' },
    { id: 'august', color: '#92412c', name: 'Cách mạng Tháng Tám', date: '19/08' },
    { id: 'september', color: '#9e1d30', name: 'Quốc khánh Việt Nam', date: '02/09' },
    { id: 'october', color: '#126153', name: 'Phụ nữ Việt Nam', date: '20/10' },
    { id: 'november', color: '#704131', name: 'Nhà giáo Việt Nam', date: '20/11' },
    { id: 'december', color: '#18553c', name: 'Merry Christmas' },
  ];

  // Gregorian MMDD for the non-leap lunar months in Vietnam (UTC+7), 2020–2099.
  // Cross-checked with @lunar-calendar/sdk 0.2.0 and @tuquet/lunar 0.1.0.
  // Intl's Chinese calendar can differ by a day. Outside this range use the regular month.
  const lunarHolidays = [
    {
      id: 'hung-kings', previewMonth: 4, color: '#795328', name: 'Giỗ Tổ Hùng Vương', date: '10/03 âm lịch',
      dates: [
        402, 421, 410, 429, 418, 407, 426, 416, 404, 423,
        412, 401, 419, 409, 428, 417, 406, 424, 413, 403,
        420, 410, 429, 419, 407, 426, 415, 404, 422, 411,
        401, 420, 409, 428, 417, 406, 424, 413, 402, 421,
        410, 331, 419, 408, 426, 415, 404, 423, 411, 401,
        420, 409, 427, 416, 405, 424, 413, 402, 421, 411,
        330, 418, 407, 426, 414, 403, 422, 412, 401, 420,
        409, 428, 416, 405, 424, 413, 402, 421, 411, 429,
      ],
    },
    {
      id: 'mid-autumn', previewMonth: 9, color: '#4b377e', name: 'Tết Trung thu', date: '15/08 âm lịch',
      dates: [
        1001, 921, 910, 929, 917, 1006, 925, 915, 1003, 922,
        912, 1001, 919, 908, 926, 916, 1004, 924, 913, 1002,
        920, 909, 928, 917, 1005, 925, 915, 1004, 922, 911,
        930, 919, 907, 926, 916, 1005, 924, 913, 1002, 921,
        909, 928, 917, 1006, 925, 914, 1003, 923, 911, 929,
        919, 908, 926, 916, 1005, 924, 912, 1001, 920, 910,
        927, 917, 1006, 926, 914, 1003, 922, 911, 929, 918,
        908, 927, 916, 1005, 924, 913, 930, 920, 909, 928,
      ],
    },
  ];

  const decemberHolidays = [
    { id: 'christmas-eve', day: 24, color: '#383965', name: 'Đêm Noel' },
    { id: 'new-years-eve', day: 31, color: '#30376c', name: 'Đêm giao thừa' },
  ].map(theme => ({ ...theme, previewMonth: 12, date: theme.day + '/12' }));
  const holidays = [...lunarHolidays, ...decemberHolidays];

  function lunarHolidayDate(holiday, year) {
    const code = holiday.dates[year - 2020];
    return code ? new Date(year, Math.floor(code / 100) - 1, code % 100) : null;
  }

  function currentHoliday(now) {
    if (now.getMonth() === 11) return decemberHolidays.find(theme => theme.day === now.getDate());
    const year = now.getFullYear();
    // Compare local calendar dates, including windows that cross a month boundary.
    const today = new Date(year, now.getMonth(), now.getDate());
    const inTwoDays = new Date(year, now.getMonth(), now.getDate() + 2);
    return lunarHolidays.find(holiday => {
      const date = lunarHolidayDate(holiday, year);
      return date && today <= date && date <= inTwoDays;
    });
  }

  function addChoice(group, theme, title, subtitle) {
    const button = document.createElement('button');
    button.className = 'theme-choice';
    button.value = theme.id;
    const sample = document.createElement('span');
    sample.className = 'theme-sample';
    sample.setAttribute('aria-hidden', 'true');
    if (theme.date) sample.dataset.event = theme.id;
    const caption = document.createElement('span');
    caption.textContent = title;
    const detail = document.createElement('small');
    if (!theme.date) detail.lang = 'en';
    detail.textContent = subtitle;
    caption.append(detail);
    button.append(sample, caption);
    group.append(button);
  }

  const monthChoices = picker.querySelector('#monthChoices');
  const holidayChoices = picker.querySelector('#holidayChoices');
  months.forEach((theme, i) => addChoice(monthChoices, theme, 'Tháng ' + (i + 1), theme.name));
  holidays.forEach(theme => addChoice(holidayChoices, theme, theme.name, theme.date));
  const choices = picker.querySelectorAll('.theme-choice');
  const modes = new Set(Array.from(choices, choice => choice.value));
  let mode;
  let midnightTimer;

  function readPreference() {
    try { return localStorage.getItem(modeKey); } catch { return null; }
  }

  // A short display above the river. The illustration still shows fireworks at rest.
  function playFireworks() {
    const reduced = matchMedia('(prefers-reduced-motion: reduce)');
    if (reduced.matches || document.hidden) return;
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const width = scene.clientWidth, height = scene.clientHeight;
    const scale = Math.min(devicePixelRatio, 2);
    canvas.width = Math.round(width * scale);
    canvas.height = Math.round(height * scale);
    ctx.scale(scale, scale);
    ctx.globalCompositeOperation = 'lighter';
    ctx.lineCap = 'round';
    scene.replaceChildren(canvas);

    // Time in seconds, position in the sky, radius relative to the scene, colour.
    const bursts = [
      [0, .62, .28, .28, '#ffc170'], [.46, .73, .22, .16, '#ff81a9'],
      [1.08, .39, .32, .21, '#90caff'], [1.68, .55, .19, .19, '#ff90ba'],
      [2.38, .72, .30, .22, '#ffbe78'], [2.86, .46, .27, .22, '#ff88b6'],
      [3.14, .61, .29, .31, '#ffce78'],
    ];
    const launch = .42, duration = 1.27;
    const start = performance.now();
    function draw(now) {
      const elapsed = (now - start) / 1000;
      if (!canvas.isConnected || reduced.matches || document.hidden ||
          elapsed > bursts.at(-1)[0] + launch + duration) {
        canvas.remove();
        return;
      }
      ctx.clearRect(0, 0, width, height);
      for (const [delay, x, y, size, color] of bursts) {
        const age = elapsed - delay;
        if (age < 0 || age > launch + duration) continue;
        const cx = width * (width < height * 2 ? x - .16 : x);
        const cy = height * y;
        const radius = Math.min(height, width * .68) * size;
        if (age < launch) {
          const remaining = 1 - age / launch;
          const top = cy + (.65 * height - cy) * remaining ** 1.5;
          const tail = ctx.createLinearGradient(0, top, 0, top + radius);
          tail.addColorStop(0, '#fff6cc');
          tail.addColorStop(1, color + '00');
          ctx.globalAlpha = 1;
          ctx.fillStyle = tail;
          ctx.fillRect(cx, top, 1.3, Math.min(radius, .65 * height - top));
          continue;
        }
        const t = (age - launch) / duration;
        const glow = ctx.createRadialGradient(cx, cy, 0, cx, cy, radius);
        glow.addColorStop(0, color);
        glow.addColorStop(1, color + '00');
        ctx.globalAlpha = .45 * (1 - t) ** 3;
        ctx.fillStyle = glow;
        ctx.fillRect(cx - radius, cy - radius, radius * 2, radius * 2);

        // Air resistance slows each spark while gravity bends the fading trail.
        const distance = s => 1 - Math.exp(-4 * s);
        const drop = s => radius * .66 * s * s;
        const reach = distance(t), fall = drop(t);
        const tail = Math.max(0, t - .44), mid = (tail + t) / 2;
        const rear = distance(tail), bend = distance(mid);
        ctx.lineWidth = Math.max(.65, radius / 53);
        for (let i = 0; i < 64; i++) {
          const angle = i * 2.4 + delay;
          const speed = radius * (.78 + .22 * Math.sin(i * 17));
          const dx = Math.cos(angle) * speed, dy = Math.sin(angle) * speed;
          const brightness = (1 - t ** 2) * (.78 + .22 * Math.sin(i + t * 23));
          ctx.globalAlpha = .66 * brightness;
          ctx.strokeStyle = i % 4 ? color : '#fff4d8';
          ctx.beginPath();
          const xTip = cx + dx * reach, yTip = cy + dy * reach + fall;
          ctx.moveTo(cx + dx * rear, cy + dy * rear + drop(tail));
          ctx.lineTo(cx + dx * bend, cy + dy * bend + drop(mid));
          ctx.lineTo(xTip, yTip);
          ctx.stroke();
          ctx.globalAlpha = brightness;
          ctx.fillStyle = '#fff3ce';
          ctx.fillRect(xTip, yTip, 1, 1);
        }
      }
      requestAnimationFrame(draw);
    }
    requestAnimationFrame(draw);
  }

  function showTheme(theme, month) {
    header.dataset.month = String(month);
    document.body.style.setProperty('--season-color', theme.color);
    greeting.hidden = false;
    greeting.lang = theme.date ? 'vi' : 'en';
    greeting.textContent = theme.name;
    if (theme.date) {
      header.dataset.event = theme.id;
      const date = document.createElement('span');
      date.textContent = theme.date;
      greeting.prepend(date, ' ');
    } else {
      delete header.dataset.event;
    }
    const countdown = theme.id === 'december';
    header.toggleAttribute('data-countdown', countdown);
    scene.setAttribute('aria-hidden', String(!countdown));
    scene.replaceChildren();
    if (countdown) {
      scene.append(document.createElement('strong'), document.createElement('span'));
    } else if (theme.id === 'new-years-eve') {
      playFireworks();
    }
  }

  function applyMonth() {
    clearTimeout(midnightTimer);
    if (mode === 'default') {
      delete header.dataset.month;
      delete header.dataset.event;
      header.removeAttribute('data-countdown');
      document.body.style.removeProperty('--season-color');
      scene.replaceChildren();
      scene.setAttribute('aria-hidden', 'true');
      greeting.hidden = true;
      greeting.textContent = '';
      return;
    }
    const now = new Date();
    const automatic = mode === 'monthly';
    const holiday = automatic ? currentHoliday(now) : holidays.find(item => item.id === mode);
    const month = automatic ? now.getMonth() + 1
      : holiday?.previewMonth || months.findIndex(item => item.id === mode) + 1;
    const theme = holiday || months[month - 1];
    if (header.dataset.month !== String(month) || header.dataset.event !== (theme.date ? theme.id : undefined)) {
      showTheme(theme, month);
    }

    if (month === 1) {
      const year = now.getFullYear() + (now.getMonth() === 11 ? 1 : 0);
      greeting.textContent = theme.name + ' ' + year;
    }
    if (theme.id === 'december') {
      const days = now.getMonth() === 11 ? 25 - now.getDate() : 0;
      scene.firstElementChild.textContent = days > 0 ? String(days) : '25/12';
      scene.lastElementChild.textContent = days > 0 ? 'ngày đến Noel' : 'Giáng sinh';
    }

    // Use local midnight and recheck after sleep or a system clock change.
    const midnight = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
    midnightTimer = setTimeout(applyMonth, midnight.getTime() - now.getTime());
  }

  function selectMode(value) {
    mode = modes.has(value) ? value : 'monthly';
    for (const choice of choices) {
      choice.setAttribute('aria-pressed', String(choice.value === mode));
    }
    applyMonth();
  }

  document.querySelector('#chooseTheme').addEventListener('click', () => {
    const year = new Date().getFullYear();
    for (const holiday of lunarHolidays) {
      const date = lunarHolidayDate(holiday, year);
      const detail = holidayChoices.querySelector(`[value="${holiday.id}"] small`);
      detail.textContent = date ? holiday.date + ' · ' + date.toLocaleDateString('vi-VN') : holiday.date;
    }
    picker.showModal();
    picker.querySelector('[aria-pressed="true"]').focus();
  });
  picker.querySelector('form').addEventListener('submit', event => {
    const value = event.submitter?.value;
    if (modes.has(value)) {
      // Choosing the active scene again replays the show without a page reload.
      if (value === 'new-years-eve' && header.dataset.event === value) playFireworks();
      selectMode(value);
      try { localStorage.setItem(modeKey, value); } catch { /* Apply in this session. */ }
    }
  });
  window.addEventListener('storage', event => {
    if (event.key === modeKey || event.key === null) selectMode(readPreference());
  });
  document.addEventListener('visibilitychange', () => {
    if (!document.hidden) applyMonth();
  });
  window.addEventListener('pageshow', applyMonth);
  selectMode(readPreference());
})();
