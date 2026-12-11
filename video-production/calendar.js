(() => {
  'use strict';

  const selectedDates = new WeakMap();
  const pendingOnlyCalendars = new WeakSet();
  const legendStages = window.productionMilestones.map(({date, label}) =>
    [date, date === 'expectedPublishDate' ? '预期发布' : label]);
  legendStages.push(['publishDate', '实际发布']);
  const weekdays = ['一', '二', '三', '四', '五', '六', '日'];
  function element(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
  }

  function button(className, text, label, action) {
    const node = element('button', className, text);
    node.type = 'button';
    node.setAttribute('aria-label', label);
    node.title = label;
    node.addEventListener('click', action);
    return node;
  }

  function calendarDate(year, monthIndex, day) {
    const date = new Date(0);
    date.setUTCFullYear(year, monthIndex, day);
    return date;
  }

  function monthKey(date) {
    return String(date.getUTCFullYear()).padStart(4, '0') + '-' +
      String(date.getUTCMonth() + 1).padStart(2, '0');
  }

  function eventButton(event, date, onEdit) {
    const { item, label, state } = event;
    const description = [date, item.type, label, state, item.title, item.status].filter(Boolean).join(' · ');
    const node = button('vp-cal-event', '', description, () => onEdit(item.id));
    node.dataset.stage = event.field;
    const heading = element('span', 'vp-cal-event-heading');
    heading.append(element('span', 'vp-cal-event-kind', label));
    if (state) {
      const badge = element('span', 'milestone-state', state);
      badge.dataset.state = state;
      heading.append(badge);
    }
    const detail = element('span', 'vp-cal-event-detail');
    detail.append(element('span', 'vp-cal-event-title', item.title), element('span', 'vp-cal-event-type', item.type));
    node.append(heading, detail);
    return node;
  }

  function render(host, options) {
    const { items, month, today, onMonth, onEdit, onNew } = options;
    const hideCompleted = pendingOnlyCalendars.has(host);
    const [year, monthNumber] = month.split('-').map(Number);
    const days = calendarDate(year, monthNumber, 0).getUTCDate();
    const leadingCells = (calendarDate(year, monthNumber - 1, 1).getUTCDay() + 6) % 7;
    const events = new Map();
    for (const item of items) {
      for (const entry of window.productionMilestoneRows(item)) {
        const { date } = entry;
        if (entry.state === '不涉及' || !date || date.slice(0, 7) !== month) continue;
        const completed = item.type === '商单' ? entry.state === '已完成' : Boolean(item.publishDate || item.status === '已上线');
        if (hideCompleted && completed) continue;
        if (!events.has(date)) events.set(date, []);
        events.get(date).push({ ...entry, item });
      }
    }

    const panel = element('section', 'vp-cal');
    panel.setAttribute('aria-label', '视频交付与上线月历');
    const head = element('div', 'vp-cal-head');
    const heading = element('h2', 'vp-cal-heading', year + ' 年 ' + monthNumber + ' 月');
    heading.setAttribute('aria-live', 'polite');
    const nav = element('div', 'vp-cal-nav');
    function monthButton(offset, label, glyph) {
      const target = calendarDate(year, monthNumber - 1 + offset, 1);
      const node = button('vp-cal-arrow', glyph, label, () => onMonth(monthKey(target)));
      node.disabled = target.getUTCFullYear() < 1 || target.getUTCFullYear() > 9999;
      return node;
    }
    const current = button('vp-cal-current', '本月', '回到本月', () => {
      selectedDates.set(host, today);
      onMonth(today.slice(0, 7));
    });
    nav.append(monthButton(-1, '上个月', '‹'), current, monthButton(1, '下个月', '›'));
    head.append(heading, nav);

    const controls = element('div', 'vp-cal-controls');
    const legend = element('div', 'vp-cal-legend');
    legend.setAttribute('role', 'group');
    legend.setAttribute('aria-label', '环节颜色');
    for (const [field, label] of legendStages) {
      const key = element('span', '', label);
      key.dataset.stage = field;
      legend.append(key);
    }
    const filter = button('vp-cal-filter', '隐藏已完成', '隐藏已完成', () => {
      if (hideCompleted) pendingOnlyCalendars.delete(host);
      else pendingOnlyCalendars.add(host);
      render(host, options);
      host.querySelector('.vp-cal-filter').focus({ preventScroll: true });
    });
    filter.setAttribute('aria-pressed', String(hideCompleted));
    controls.append(legend, filter);

    const grid = element('div', 'vp-cal-grid');
    for (const day of weekdays) grid.append(element('div', 'vp-cal-weekday', '周' + day));
    const dayButtons = new Map();
    const agenda = element('section', 'vp-cal-agenda');
    agenda.setAttribute('aria-label', '当天安排');

    function selectDay(date) {
      selectedDates.set(host, date);
      for (const [key, dayButton] of dayButtons) {
        dayButton.setAttribute('aria-pressed', String(key === date));
      }
      const agendaHeader = element('div', 'vp-cal-agenda-head');
      const day = Number(date.slice(-2));
      agendaHeader.append(element('h3', '', monthNumber + ' 月 ' + day + ' 日'));
      if (onNew) agendaHeader.append(button('vp-cal-agenda-new', '＋ 新建视频', date + ' 新建视频', () => onNew(date)));
      agenda.replaceChildren(agendaHeader);
      const dayEvents = events.get(date) || [];
      for (const event of dayEvents) agenda.append(eventButton(event, date, onEdit));
      if (!dayEvents.length) agenda.append(element('p', 'vp-cal-empty', hideCompleted ? '当天没有待完成的安排' : '当天没有交付或上线安排'));
    }

    const totalCells = Math.ceil((leadingCells + days) / 7) * 7;
    for (let i = 0; i < totalCells; i++) {
      const day = i - leadingCells + 1;
      const cell = element('div', 'vp-cal-cell');
      grid.append(cell);
      if (day < 1 || day > days) {
        cell.classList.add('vp-cal-outside');
        cell.setAttribute('aria-hidden', 'true');
        cell.textContent = calendarDate(year, monthNumber - 1, day).getUTCDate();
        continue;
      }
      const date = month + '-' + String(day).padStart(2, '0');
      const dayEvents = events.get(date) || [];
      const isToday = date === today;
      cell.classList.toggle('vp-cal-today', isToday);

      const row = element('div', 'vp-cal-day-head');
      const dateNumber = element('time', 'vp-cal-number', day);
      dateNumber.dateTime = date;
      if (isToday) dateNumber.setAttribute('aria-current', 'date');
      row.append(dateNumber);
      if (onNew) row.append(button('vp-cal-add', '＋', date + ' 新建视频', () => onNew(date)));
      cell.append(row);

      const mobileButton = button('vp-cal-mobile-day', '', date + '，' + dayEvents.length + ' 项安排', () => selectDay(date));
      mobileButton.append(element('span', 'vp-cal-number', day));
      if (isToday) mobileButton.setAttribute('aria-current', 'date');
      if (dayEvents.length) {
        mobileButton.append(element('span', 'vp-cal-count', dayEvents.length));
        const markers = element('span', 'vp-cal-markers');
        markers.setAttribute('aria-hidden', 'true');
        const dayStages = new Set(dayEvents.map(event => event.field));
        for (const [field] of legendStages) {
          if (!dayStages.has(field)) continue;
          const dot = element('span', 'vp-cal-marker');
          dot.dataset.stage = field;
          markers.append(dot);
        }
        mobileButton.append(markers);
      }
      dayButtons.set(date, mobileButton);
      cell.append(mobileButton);
      for (const event of dayEvents) cell.append(eventButton(event, date, onEdit));
    }

    const remembered = selectedDates.get(host);
    const firstEvent = [...events.keys()].sort()[0];
    const defaultDay = today.slice(0, 7) === month ? today : (firstEvent || month + '-01');
    selectDay(dayButtons.has(remembered) ? remembered : defaultDay);
    panel.append(head, controls, grid, agenda);
    host.replaceChildren(panel);
  }

  window.ProductionCalendar = { render };
})();
