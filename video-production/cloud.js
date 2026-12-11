(() => {
  'use strict';

  const tableName = 'video_production_videos';
  const fields = 'id,version,title,type,status,outlineDate,scriptDate,videoDate,publishDate,notes';
  const pageSize = 500;

  async function table() {
    const access = window.InternalAccess;
    if (!access) throw new Error('统一登录组件加载失败，请刷新页面。');
    await access.ready;
    if (document.documentElement.dataset.access !== 'ready' || !access.access?.allowed || access.access.role !== 'admin') {
      throw new Error('请使用已获授权的管理员账号登录。');
    }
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
      outlineDate: commercial ? item.outlineDate || null : null,
      scriptDate: commercial ? item.scriptDate || null : null,
      videoDate: commercial ? item.videoDate || null : null,
      publishDate: item.publishDate || null
    };
    const videos = await table();
    if (!item.id) return result(await videos.insert(values).select(fields + ',created_at').single());
    return changed(await videos.update(values).eq('id', item.id).eq('version', item.version)
      .select(fields + ',created_at').maybeSingle());
  }

  async function remove(item) {
    const videos = await table();
    changed(await videos.delete().eq('id', item.id).eq('version', item.version).select('id').maybeSingle());
  }

  window.ProductionCloud = { list, save, remove };
})();
