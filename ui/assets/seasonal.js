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

  const christmasEve = {
    id: 'christmas-eve', previewMonth: 12, color: '#383965', name: 'Đêm Noel', date: '24/12',
  };
  const holidays = [...lunarHolidays, christmasEve];

  function lunarHolidayDate(holiday, year) {
    const code = holiday.dates[year - 2020];
    return code ? new Date(year, Math.floor(code / 100) - 1, code % 100) : null;
  }

  function currentHoliday(now) {
    if (now.getMonth() === 11 && now.getDate() === 24) return christmasEve;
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
