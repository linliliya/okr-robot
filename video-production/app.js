(() => {
  'use strict';

  const stages = ['规划中', '大纲中', '脚本中', '录音录屏中', '剪辑中', '待上线', '已上线'];
  const colors = ['#8e9a8e', '#c2955f', '#9283ab', '#779abb', '#bc8064', '#b6a254', '#608d72'];
  const $ = selector => document.querySelector(selector);
  const initialView = new URLSearchParams(location.search).get('view') === 'calendar' ? 'calendar' : 'board';
  const state = { items: [], loaded: false, view: initialView, type: '全部', search: '', month: dateKey().slice(0, 7) };
  const cloud = document.documentElement.dataset.storage === 'cloud';
  const videos = cloud ? window.ProductionCloud : {
    list: () => request('/api/videos'),
    save: item => item.id
      ? request('/api/videos/' + encodeURIComponent(item.id), 'PUT', item)
      : request('/api/videos', 'POST', item),
    remove: item => request('/api/videos/' + encodeURIComponent(item.id), 'DELETE', { version: item.version })
  };
  const currentAccess = () => cloud ? videos?.accessMode() : 'edit';
  let mode = currentAccess();
  let dragged = null;
  let loadRevision = 0;
  let toastTimer;
  let lastDay = dateKey();

  function dateKey(date = new Date()) {
    const pad = n => String(n).padStart(2, '0');
    return [date.getFullYear(), pad(date.getMonth() + 1), pad(date.getDate())].join('-');
  }
  function relativeDay(offset) {
    const date = new Date();
    date.setDate(date.getDate() + offset);
    return dateKey(date);
  }
  function element(tag, cls, value) {
    const node = document.createElement(tag);
    if (cls) node.className = cls;
    if (value != null) node.textContent = value;
    return node;
  }
  function icon(name) {
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('class', 'icon');
    svg.setAttribute('aria-hidden', 'true');
    const use = document.createElementNS(svg.namespaceURI, 'use');
    use.setAttribute('href', '#i-' + name);
    svg.append(use);
    return svg;
  }
  function notify(text) {
    clearTimeout(toastTimer);
    $('#toast').textContent = text;
    toastTimer = setTimeout(() => { $('#toast').textContent = ''; }, 4500);
  }
  function showLoadError(message) {
    $('#error-box').hidden = !message;
    $('#error-box span').textContent = message;
  }
  async function request(url, method = 'GET', data) {
    let response;
    try {
      response = await fetch(url, { method, cache: 'no-store', ...(data ? {
        headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(data)
      } : {}) });
    } catch {
      throw new Error('无法连接本机工作区，请重新启动制作看板。');
    }
    if (!response.ok) {
      const result = await response.json().catch(() => ({}));
      const error = new Error(result.error || '操作未完成，请重试。');
      error.status = response.status;
      throw error;
    }
    return response.status === 204 ? null : response.json();
  }
  async function refresh() {
    const revision = ++loadRevision;
    try {
      if (!videos) throw new Error('团队数据库组件加载失败，请刷新页面。');
      const items = await videos.list();
      if (revision !== loadRevision) return;
      if (!Array.isArray(items)) throw new Error('视频记录加载失败，请刷新页面。');
      const changed = !state.loaded || JSON.stringify(items) !== JSON.stringify(state.items);
      state.items = items;
      state.loaded = true;
      showLoadError('');
      if (changed || dateKey() !== lastDay) render();
    } catch (error) {
      if (revision === loadRevision) showLoadError(error.message);
    }
  }
  async function write(operation, item) {
    try {
      return await videos[operation](item);
    } catch (error) {
      if ([404, 409].includes(error.status)) void refresh();
      throw error;
    }
  }
  async function save(item) {
    const updating = Boolean(item.id);
    const saved = await write('save', item);
    ++loadRevision;
    const index = state.items.findIndex(other => other.id === saved.id);
    if (index === -1) state.items.unshift(saved);
    else state.items[index] = saved;
    showLoadError('');
    render();
    notify(updating ? '视频已更新' : '视频已创建');
  }
  async function remove(item) {
    await write('remove', item);
    ++loadRevision;
    state.items = state.items.filter(other => other.id !== item.id);
    render();
    notify('视频已删除');
  }
  function edit(id, defaults = {}, trigger = document.activeElement) {
    const item = state.items.find(item => item.id === id);
    if (id && !item) return;
    const access = currentAccess();
    if (access === 'read' && item) window.ProductionEditor.view(item, trigger);
    if (access !== 'edit') return;
    window.ProductionEditor.open({
      item: item || null,
      defaults: {type: state.type === '商单' ? '商单' : '日常', ...defaults},
      onSave: save, onDelete: remove, trigger
    });
  }
  function createCard(item) {
    const card = element('button', 'video-card');
    card.type = 'button';
    card.dataset.id = item.id;
    card.draggable = mode === 'edit';
    card.setAttribute('aria-label', (card.draggable ? '编辑' : '查看') + item.type + '视频：' + item.title);
    card.onclick = () => edit(item.id, {}, card);
    card.ondragstart = event => {
      if (!card.draggable) return event.preventDefault();
      dragged = item;
      event.dataTransfer.setData('text/plain', item.id);
      event.dataTransfer.effectAllowed = 'move';
      card.classList.add('dragging');
    };
    card.ondragend = () => {
      dragged = null;
      card.classList.remove('dragging');
      document.querySelectorAll('.drag-over').forEach(node => node.classList.remove('drag-over'));
    };
    card.append(element('span', 'tag' + (item.type === '商单' ? ' business' : ''), item.type),
      element('strong', 'video-title', item.title));
    const dates = element('span', 'card-dates');
    for (const entry of window.productionMilestoneRows(item)) {
      if (!entry.date || entry.state === '不涉及') continue;
      const row = element('span', 'card-date');
      const detail = element('span', 'card-date-detail');
      const time = element('time', '', entry.date.slice(5).replace('-', '/'));
      time.dateTime = entry.date;
      time.title = entry.date;
      detail.append(element('span', 'card-date-label', entry.label), time);
      row.append(detail);
      if (entry.state) {
        const badge = element('span', 'milestone-state', entry.state);
        badge.dataset.state = entry.state;
        row.append(badge);
      }
      dates.append(row);
    }
    if (dates.childElementCount) card.append(dates);
    return card;
  }
  function renderBoard(items) {
    const board = $('#board');
    const scroll = board.scrollLeft;
    board.replaceChildren();
    stages.forEach((stage, i) => {
      const lane = element('section', 'lane');
      lane.style.setProperty('--stage', colors[i]);
      lane.setAttribute('aria-label', stage);
      const laneItems = items.filter(item => item.status === stage);
      const heading = element('div', 'lane-heading');
      heading.append(element('h3', '', stage), element('span', 'lane-count', laneItems.length));
      lane.append(heading, ...laneItems.map(createCard));
      board.append(lane);
      if (mode !== 'edit') return;
      const add = element('button', 'add-card');
      add.type = 'button';
      add.setAttribute('aria-label', '在' + stage + '添加视频');
      add.append(icon('plus'), document.createTextNode('添加视频'));
      add.disabled = !state.loaded;
      add.onclick = () => edit(null, { status: stage }, add);
      lane.append(add);
      lane.ondragover = event => {
        if (!dragged) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = 'move';
        lane.classList.add('drag-over');
      };
      lane.ondragleave = event => {
        if (!lane.contains(event.relatedTarget)) lane.classList.remove('drag-over');
      };
      lane.ondrop = async event => {
        event.preventDefault();
        const item = dragged;
        dragged = null;
        lane.classList.remove('drag-over');
        if (item && item.status !== stage) {
          try { await save({...item, status: stage}); }
          catch (error) { notify(error.message); }
        }
      };
    });
    board.scrollLeft = scroll;
  }
  function pendingDeliveries(items) {
    const entries = [];
    for (const item of items) {
      if (item.type !== '商单') continue;
      for (const entry of window.productionMilestoneRows(item)) {
        if (entry.state === '待完成' && entry.date) entries.push({ ...entry, item });
      }
    }
    return entries.sort((a, b) => a.date.localeCompare(b.date));
  }
  function renderSummary() {
    const items = state.items;
    const monday = -((new Date().getDay() + 6) % 7);
    const weekStart = relativeDay(monday), weekEnd = relativeDay(monday + 6);
    const dates = pendingDeliveries(items);
    $('#count-active').textContent = items.filter(item => stages.indexOf(item.status) < 5).length;
    $('#count-ready').textContent = items.filter(item => item.status === '待上线').length;
    $('#count-week').textContent = dates.filter(entry => entry.date >= weekStart && entry.date <= weekEnd).length;
    $('#count-live').textContent = items.filter(item => item.status === '已上线').length;
    const list = $('#deliveries');
    list.replaceChildren();
    const upcoming = dates.filter(entry => entry.date >= lastDay && entry.date <= relativeDay(13));
    upcoming.forEach(({item, label, date}) => {
      const row = element('button', 'due-row');
      const time = element('time', '', date.slice(5).replace('-', '/'));
      time.dateTime = date;
      row.append(time, element('span', 'tag business', label), element('span', 'due-title', item.title), element('span', 'due-stage', item.status));
      row.onclick = () => edit(item.id, {}, row);
      list.append(row);
    });
    if (!upcoming.length) list.append(element('p', 'empty-deliveries', '未来 14 天暂无已排期的商单待办'));
  }
  function render() {
    const editable = mode === 'edit';
    $('#new-video').hidden = !editable;
    $('#new-video').disabled = !state.loaded;
    $('#editing-hint').hidden = !editable;
    if (cloud) $('#workspace-label').textContent = mode === 'read' ? '团队工作区 · 只读' : '团队工作区';
    lastDay = dateKey();
    $('#current-date').textContent = new Intl.DateTimeFormat('zh-CN', {month:'long', day:'numeric', weekday:'long'}).format(new Date());
    $('#current-date').dateTime = lastDay;
    const filtered = state.items.filter(item => (state.type === '全部' || item.type === state.type) &&
      item.title.toLocaleLowerCase().includes(state.search));
    document.querySelectorAll('[data-view]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.view === state.view)));
    document.querySelectorAll('[data-type]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.type === state.type)));
    const board = state.view === 'board';
    $('#board-panel').hidden = !board;
    $('#calendar-panel').hidden = board;
    $('#delivery-section').hidden = !board || state.type === '日常' || !!state.search || !state.loaded;
    $('#no-matches').hidden = !state.loaded || filtered.length > 0 || (state.type === '全部' && !state.search);
    if (state.loaded) renderSummary();
    if (board) renderBoard(filtered);
    else window.ProductionCalendar.render($('#calendar-panel'), {
      items: filtered, month: state.month, today: lastDay,
      onMonth: month => { state.month = month; render(); },
      onEdit: id => edit(id),
      onNew: editable && state.loaded ? date => edit(null, {expectedPublishDate: date}) : null
    });
  }

  if (cloud) {
    // The shared gate rechecks access after sign-in, on focus and every 30 seconds.
    new MutationObserver(() => {
      const next = currentAccess();
      if (mode === next) return;
      mode = next;
      ++loadRevision;
      dragged = null;
      document.querySelector('.vp-editor[open]')?.close();
      state.items = [];
      state.loaded = false;
      render();
      if (mode) void refresh();
    }).observe(document.documentElement, {attributes: true, attributeFilter: ['data-access']});
    $('#workspace-link').href = '/';
    $('#workspace-link').textContent = '返回工具首页';
    setInterval(() => {
      if (!document.hidden && document.documentElement.dataset.access === 'ready') void refresh();
    }, 30000);
  }
  $('#new-video').onclick = () => edit(null);
  $('#retry').onclick = refresh;
  document.querySelectorAll('[data-view]').forEach(button => {
    button.onclick = () => {
      const view = button.dataset.view;
      if (state.view === view) return;
      const url = new URL(location.href);
      if (view === 'calendar') url.searchParams.set('view', view);
      else url.searchParams.delete('view');
      history.replaceState(history.state, '', url);
      state.view = view;
      render();
    };
  });
  document.querySelectorAll('[data-type]').forEach(button => {
    button.onclick = () => { state.type = button.dataset.type; render(); };
  });
  $('#search').oninput = event => { state.search = event.target.value.trim().toLocaleLowerCase(); render(); };
  $('#clear-filters').onclick = () => { $('#search').value = ''; state.search = ''; state.type = '全部'; render(); };
  window.addEventListener('focus', refresh);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) void refresh(); });
  render();
  if (!cloud || mode || !videos) void refresh();
})();
