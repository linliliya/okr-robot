(() => {
  'use strict';

  const tableName = 'video_production_videos';
  const milestones = window.productionMilestones;
  const fields = ['id', 'version', 'title', 'type', 'status', 'notes', 'publishDate',
    ...milestones.flatMap(({date, state}) => [date, state])].join(',');
  const pageSize = 500;

  function accessMode() {
    const access = window.InternalAccess?.access;
    if (document.documentElement.dataset.access !== 'ready' || !access?.allowed ||
        !access.apps?.includes('video-production')) return null;
    return access.role === 'admin' ? 'edit' : 'read';
  }

  async function table(write = false) {
    const access = window.InternalAccess;
    if (!access) throw new Error('统一登录组件加载失败，请刷新页面。');
    await access.ready;
    const mode = accessMode();
    if (!mode) throw new Error('当前账号没有制作台访问权限。');
    if (write && mode !== 'edit') throw new Error('仅管理员可以修改视频记录。');
    return access.client.from(tableName);
  }

  function result(response) {
    const { data, error } = response;
    if (!error) return data;
    if (error.code === '42501' || response.status === 401 || response.status === 403) {
      throw new Error('账号权限已变更，请重新登录后再试。');
    }
    if (['23514', '23502', '22007', '22008'].includes(error.code)) {
      throw new Error('请核对视频内容和交付日期后重新保存。');
    }
    throw new Error('团队数据库请求失败，请检查网络后重试。');
  }

  async function list() {
    const rows = [];
    let last = null;
    for (;;) {
      const videos = await table();
      let query = videos.select(fields + ',created_at').order('created_at', {ascending: false})
        .order('id', {ascending: false}).limit(pageSize);
      if (last) {
        query = query.or('created_at.lt.' + last.created_at +
          ',and(created_at.eq.' + last.created_at + ',id.lt.' + last.id + ')');
      }
      const page = result(await query);
      rows.push(...page);
      if (page.length < pageSize) return rows;
      last = page[page.length - 1];
    }
  }

  function changed(response) {
    const row = result(response);
    if (row) return row;
    const error = new Error('视频已在其他页面更新或删除，请关闭编辑面板后重新打开。');
    error.status = 409;
    throw error;
  }

  async function save(item) {
    const commercial = item.type === '商单';
    const values = {
      title: item.title, type: item.type, status: item.status, notes: item.notes || '',
      publishDate: item.publishDate || null
    };
    for (const {date, state} of milestones) {
      const publish = state === 'publishState';
      const progress = commercial ? item[state] || '待完成' : '待完成';
      values[state] = progress;
      values[date] = (commercial || publish) && progress !== '不涉及' ? item[date] || null : null;
      if (publish && progress === '不涉及') values.publishDate = null;
    }
    if (values.publishDate) values.publishState = '已完成';
    const videos = await table(true);
    if (!item.id) return result(await videos.insert(values).select(fields + ',created_at').single());
    return changed(await videos.update(values).eq('id', item.id).eq('version', item.version)
      .select(fields + ',created_at').maybeSingle());
  }

  async function remove(item) {
    const videos = await table(true);
    changed(await videos.delete().eq('id', item.id).eq('version', item.version).select('id').maybeSingle());
  }

  window.ProductionCloud = { accessMode, list, save, remove };
})();
