(() => {
  'use strict';

  const statuses = ['规划中', '大纲中', '脚本中', '录音录屏中', '剪辑中', '待上线', '已上线'];
  const milestoneStates = ['待完成', '已完成', '不涉及'];
  const milestones = window.productionMilestones;
  const deliveries = milestones.filter(step => step.state !== 'publishState');

  function stateSelect(label, name) {
    return `<select class="ve-state" name="${name}" aria-label="${label}状态">
      ${milestoneStates.map(value => `<option>${value}</option>`).join('')}
    </select>`;
  }

  function open({ item = null, defaults = {}, onSave, onDelete, trigger = document.activeElement }) {
    if (document.querySelector('.vp-editor[open]')) return;

    const dialog = document.createElement('dialog');
    dialog.className = 'vp-editor';
    dialog.setAttribute('aria-labelledby', 'vp-editor-heading');
    // Only fixed UI labels are interpolated. Record values are assigned through the form controls.
    dialog.innerHTML = `
      <form class="ve-form">
        <header class="ve-heading">
          <h2 id="vp-editor-heading">${item ? '编辑视频' : '新建视频'}</h2>
          <button type="button" class="ve-close" aria-label="关闭编辑面板">
            <svg aria-hidden="true" viewBox="0 0 24 24"><path d="m6 6 12 12m0-12L6 18"/></svg>
          </button>
        </header>
        <div class="ve-fields">
          <label class="ve-field">视频标题<input name="title" type="text" placeholder="输入视频标题" autocomplete="off" required autofocus></label>
          <fieldset class="ve-type"><legend>内容类型</legend>
            <div class="ve-choices">
              <label><input type="radio" name="type" value="日常"><span>日常</span></label>
              <label><input type="radio" name="type" value="商单"><span>商单</span></label>
            </div>
          </fieldset>
          <label class="ve-field">制作状态<select name="status">
            ${statuses.map(status => `<option>${status}</option>`).join('')}
          </select></label>
          <fieldset class="ve-deliveries"><legend>商单环节 <small>日期选填</small></legend>
            ${deliveries.map(({label, date, state}) => `
              <div class="ve-step">
                <label for="ve-${date}">${label}</label>
                <input id="ve-${date}" name="${date}" type="date" aria-label="${label}日期">
                ${stateSelect(label, state)}
              </div>`).join('')}
          </fieldset>
          <fieldset class="ve-publication"><legend>发布排期 <small>日期选填</small></legend>
            <div class="ve-publish-state"><span>上线状态</span>${stateSelect('上线', 'publishState')}</div>
            <div class="ve-publish-dates">
              <label class="ve-field">预期发布日<input type="date" name="expectedPublishDate"></label>
              <label class="ve-field">实际发布日<input type="date" name="publishDate"></label>
            </div>
          </fieldset>
          <label class="ve-field"><span>制作备注 <small>选填</small></span><textarea rows="3" name="notes" placeholder="补充制作要点或交接信息"></textarea></label>
        </div>
        <footer class="ve-footer">
          <p class="ve-error" role="alert" hidden></p>
          <div class="ve-actions">
            <button type="button" class="ve-remove" hidden>删除视频</button>
            <button type="button" class="ve-cancel">取消</button>
            <button type="submit" class="ve-save">保存视频</button>
          </div>
          <div class="ve-confirm" hidden>
            <p>确定删除这条视频记录？</p>
            <button type="button" class="ve-keep">保留视频</button>
            <button type="button" class="ve-destroy">确认删除</button>
          </div>
        </footer>
      </form>`;

    const form = dialog.querySelector('form');
    const fields = form.elements;
    const dates = dialog.querySelector('.ve-deliveries');
    const message = dialog.querySelector('.ve-error');
    const actions = dialog.querySelector('.ve-actions');
    const confirmation = dialog.querySelector('.ve-confirm');
    const remove = dialog.querySelector('.ve-remove');
    const save = dialog.querySelector('.ve-save');
    const destroy = dialog.querySelector('.ve-destroy');
    const data = item || defaults;
    fields.type.value = data.type === '商单' ? '商单' : '日常';
    fields.status.value = statuses.includes(data.status) ? data.status : statuses[0];
    for (const name of ['title', 'publishDate', 'notes', ...milestones.map(step => step.date)]) {
      fields[name].value = data[name] || '';
    }
    for (const {state} of milestones) {
      fields[state].value = milestoneStates.includes(data[state]) ? data[state] : '待完成';
    }

    function updateDeliveryFields() {
      const commercial = fields.type.value === '商单';
      dates.hidden = dates.disabled = !commercial;
      dialog.querySelector('.ve-publish-state').hidden = !commercial;
      fields.publishState.disabled = !commercial;
      const skipPublication = commercial && fields.publishState.value === '不涉及';
      fields.expectedPublishDate.disabled = fields.publishDate.disabled = skipPublication;
      if (commercial && fields.publishDate.value && !skipPublication) fields.publishState.value = '已完成';
      fields.publishState.options[0].disabled = Boolean(fields.publishDate.value);
      for (const {state, date} of deliveries) {
        fields[date].disabled = fields[state].value === '不涉及';
      }
      for (const {state} of milestones) fields[state].dataset.value = fields[state].value;
    }

    updateDeliveryFields();
    form.addEventListener('input', () => {
      fields.title.setCustomValidity('');
      message.hidden = true;
      updateDeliveryFields();
    });
    form.addEventListener('change', updateDeliveryFields);

    let busy = false;
    const close = () => { if (!busy) dialog.close(); };
    dialog.querySelector('.ve-close').addEventListener('click', close);
    dialog.querySelector('.ve-cancel').addEventListener('click', close);
    dialog.addEventListener('cancel', event => { if (busy) event.preventDefault(); });
    dialog.addEventListener('close', () => {
      dialog.remove();
      const returnTo = trigger?.isConnected ? trigger : document.getElementById('new-video');
      returnTo?.focus({ preventScroll: true });
    }, { once: true });

    async function commit(operation, button, pendingLabel) {
      if (busy) return;
      busy = true;
      const previousLabel = button.textContent;
      button.textContent = pendingLabel;
      form.inert = true;
      form.setAttribute('aria-busy', 'true');
      try {
        await operation();
        dialog.close();
      } catch (error) {
        message.textContent = error?.message || '操作失败，请重试。';
        message.hidden = false;
      } finally {
        busy = false;
        form.inert = false;
        form.removeAttribute('aria-busy');
        button.textContent = previousLabel;
        if (dialog.open) button.focus();
      }
    }

    form.addEventListener('submit', event => {
      event.preventDefault();
      if (busy || !confirmation.hidden) return;
      const title = fields.title.value.trim();
      if (!title) {
        fields.title.setCustomValidity('请输入视频标题。');
        fields.title.reportValidity();
        return;
      }
      updateDeliveryFields();
      if (!form.reportValidity()) return;
      const record = {
        ...item,
        title,
        type: fields.type.value,
        status: fields.status.value,
        notes: fields.notes.value.trim(),
        expectedPublishDate: fields.expectedPublishDate.disabled ? '' : fields.expectedPublishDate.value,
        publishDate: fields.publishDate.disabled ? '' : fields.publishDate.value,
        publishState: fields.publishState.value,
      };
      if (record.type === '日常') record.publishState = record.publishDate ? '已完成' : '待完成';
      for (const {state, date} of deliveries) {
        record[state] = dates.disabled ? '待完成' : fields[state].value;
        record[date] = dates.disabled || fields[date].disabled ? '' : fields[date].value;
      }
      commit(() => onSave(record), save, '保存中…');
    });

    remove.hidden = !item || !onDelete;
    const keep = dialog.querySelector('.ve-keep');
    remove.addEventListener('click', () => {
      message.hidden = true;
      actions.hidden = true;
      confirmation.hidden = false;
      keep.focus();
    });
    keep.addEventListener('click', () => {
      message.hidden = true;
      confirmation.hidden = true;
      actions.hidden = false;
      remove.focus();
    });
    destroy.addEventListener('click', () => commit(() => onDelete(item), destroy, '删除中…'));

    document.body.append(dialog);
    dialog.showModal();
    fields.title.focus({ preventScroll: true });
  }

  function view(item, trigger = document.activeElement) {
    if (document.querySelector('.vp-editor[open]')) return;
    const dialog = document.createElement('dialog');
    dialog.className = 'vp-editor';
    dialog.setAttribute('aria-labelledby', 'vp-detail-heading');
    dialog.innerHTML = `
      <div class="ve-form">
        <header class="ve-heading">
          <h2 id="vp-detail-heading">视频详情</h2>
          <button type="button" class="ve-close" aria-label="关闭详情">×</button>
        </header>
        <div class="ve-fields">
          <h3 class="ve-detail-title"></h3>
          <dl class="ve-details"></dl>
        </div>
      </div>`;
    dialog.querySelector('.ve-detail-title').textContent = item.title;
    const details = dialog.querySelector('.ve-details');
    function add(label, value) {
      const term = document.createElement('dt');
      term.textContent = label;
      const detail = document.createElement('dd');
      detail.textContent = value;
      details.append(term, detail);
    }
    add('内容类型', item.type);
    add('制作状态', item.status);
    for (const step of window.productionMilestoneRows(item)) {
      add(step.label, [step.date, step.state].filter(Boolean).join(' · '));
    }
    if (item.notes) add('制作备注', item.notes);
    dialog.querySelector('.ve-close').onclick = () => dialog.close();
    dialog.addEventListener('close', () => {
      dialog.remove();
      const returnTo = trigger?.isConnected ? trigger : document.querySelector('[data-view][aria-pressed="true"]');
      returnTo?.focus({preventScroll: true});
    }, {once: true});
    document.body.append(dialog);
    dialog.showModal();
  }

  window.ProductionEditor = { open, view };
})();
